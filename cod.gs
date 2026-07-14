function doGet(e) {
  try {
    // الطلبات الخاصة بلوحة التحكم
    if (e.parameter.action === 'adminPanel') {
      return showAdminPanel();
    }
    
    if (e.parameter.action === 'resetPassword') {
      return HtmlService.createTemplateFromFile('reset-password').evaluate()
        .setTitle('استعادة كلمة السر')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (e.parameter.pagee === 'create-account') {
      return showCreateAccountPage();
    }

    if (e.parameter.page === 'technical-support') {
      return showTechnicalSupport();
    }

    if (e.parameter.page === 'first-year-schedule') {
      return showFirstYearSchedule();
    }
    
    // الطلبات الخاصة بالاختبارات الإلكترونية
    if (e.parameter.pagee === 'student-exam') {
      return showStudentExamPage();
    }
    
    if (e.parameter.page === 'create-exams') {
      return showCreateExamsPage();
    }
    
    if (e.parameter.page === 'exam-results') {
      return showExamResultsPage();
    }

    if (e.parameter.page === 'all-data') {
      return showAllDataPage();
    }

    if (e.parameter.pagee === 'support-admin') {
      return showSupportAdmin();
    }
    
    // الطلبات الخاصة بلوحة التحكم
    if (e.parameter.action === 'adminPanel') {
      return showAdminPanel();
    }

    if (e.parameter.action === 'backup') {
      return handleBackupRequest(e);
    }
    
    if (e.parameter.pagee === 'attendance') {
      return HtmlService.createHtmlOutputFromFile('AttendancePage')
        .setTitle('بوابة الحضور والغياب')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
    
    // الصفحة الرئيسية (تسجيل دخول الطالب)
    var template = HtmlService.createTemplateFromFile('index');
    template.message = '';
    template.lastUpdated = getLastUpdated();
    return template.evaluate()
      .setTitle('بوابة الطالب')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
      
  } catch (error) {
    console.error('Error in doGet:', error);
    var template = HtmlService.createTemplateFromFile('index');
    template.message = 'حدث خطأ في البوابة: ' + error.message;
    template.lastUpdated = getLastUpdated();
    return template.evaluate()
      .setTitle('بوابة الطالب')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}
// دالة محسنة لجلب جميع البيانات بسرعة
function getAllDataFromSheetsOptimized() {
  try {
    console.log('🚀 بدء جلب البيانات بطريقة محسنة...');
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const result = {
      success: true,
      data: {},
      stats: {
        totalStudents: 0,
        totalCourses: 0,
        totalAttendance: 0,
        totalWarnings: 0,
        totalExams: 0,
        totalSupportTickets: 0
      },
      sheets: []
    };
    
    // قائمة الأوراق الرئيسية فقط (بدون الأوراق الكبيرة)
    const mainSheets = [
      { name: 'الطلاب', id: 'students' },
      { name: 'الانذارات', id: 'warnings' },
      { name: 'الحالة_الدراسية', id: 'status' },
      { name: 'الاختبارات', id: 'exams' },
      { name: 'طلبات_الدعم', id: 'support_tickets' },
      { name: 'إعدادات_الفئات_الأولى', id: 'class_settings_first' },
      { name: 'إعدادات_الفئات', id: 'class_settings' },
      { name: 'برنامج_الدوام', id: 'schedule' },
      { name: 'برنامج_أولى', id: 'schedule_first' },
      { name: 'المشرفين', id: 'admins' }
    ];
    
    // جلب البيانات الأساسية أولاً
    for (const sheetInfo of mainSheets) {
      try {
        const sheet = ss.getSheetByName(sheetInfo.name);
        if (!sheet) {
          console.log(`⚠️ الورقة غير موجودة: ${sheetInfo.name}`);
          continue;
        }
        
        const lastRow = sheet.getLastRow();
        const lastColumn = sheet.getLastColumn();
        
        // الحد من عدد الصفوف المعروضة (100 صف كحد أقصى)
        const displayRows = Math.min(lastRow, 100);
        
        if (displayRows > 0) {
          const data = sheet.getRange(1, 1, displayRows, lastColumn).getDisplayValues();
          
          result.data[sheetInfo.id] = {
            name: sheetInfo.name,
            headers: data[0],
            data: data.slice(1, 11), // أول 10 صفوف فقط للعرض
            totalRows: lastRow - 1,
            hasMore: lastRow > 11
          };
          
          // تحديث الإحصائيات
          updateStats(result.stats, sheetInfo.id, lastRow - 1);
          
          result.sheets.push({
            id: sheetInfo.id,
            name: sheetInfo.name,
            count: lastRow - 1
          });
          
          console.log(`✅ ${sheetInfo.name}: ${lastRow - 1} صف (يعرض أول 10 صفوف)`);
        }
      } catch (error) {
        console.error(`❌ خطأ في ${sheetInfo.name}:`, error);
      }
    }
    
    // جلب الإحصائيات للجداول الكبيرة بدون تحميل البيانات
    try {
      // جلب عدد الطلاب
      const studentsSheet = ss.getSheetByName('الطلاب');
      if (studentsSheet) {
        // دوال عرض الانذارات والحالة كانت مخصصة للواجهة (client-side) وقد أزيلت من سكربت الخادم.
        // احتفظ بمنطق العرض داخل ملفات HTML/JS واستخدم دوال الخادم مثل `getAllWarnings()` و `getAllStatus()` عبر `google.script.run` من الواجهة.
          totalScore: examsData[i][headers.indexOf('الدرجة_النهائية') || 5]
        };
        break;
      }
    }
    
    if (!examData) {
      throw new Error("لم يتم العثور على الاختبار");
    }
    
    // جلب أسئلة الاختبار بدون خلط
    const questionsData = questionsSheet.getDataRange().getValues();
    const questionHeaders = questionsData[0];
    const examIdIndex = questionHeaders.indexOf('معرف_الاختبار') || 0;
    const questionNumIndex = questionHeaders.indexOf('رقم_السؤال') || 1;
    const textIndex = questionHeaders.indexOf('نص_السؤال') || 2;
    const optionsIndex = questionHeaders.indexOf('الخيارات') || 3;
    const correctIndex = questionHeaders.indexOf('الإجابة_الصحيحة') || 4;
    const pointsIndex = questionHeaders.indexOf('النقاط') || 5;
    
    const questions = [];
    
    for (let i = 1; i < questionsData.length; i++) {
      if (questionsData[i][examIdIndex] == examId) {
        const options = questionsData[i][optionsIndex] ? questionsData[i][optionsIndex].split('|') : [];
        
        // الحفاظ على الترتيب الأصلي للأسئلة والخيارات
        questions.push({
          id: i, // إضافة معرف الصف للحفاظ على الترتيب
          text: questionsData[i][textIndex] || 'بدون نص',
          options: options, // الخيارات بالترتيب الأصلي
          correctAnswer: parseInt(questionsData[i][correctIndex]) || 0,
          points: parseInt(questionsData[i][pointsIndex]) || 1,
          order: parseInt(questionsData[i][questionNumIndex]) || (i - 1) // ترتيب السؤال
        });
      }
    }
    
    if (questions.length === 0) {
      throw new Error("لا توجد أسئلة لهذا الاختبار");
    }
    
    // ترتيب الأسئلة حسب رقم السؤال (بدون خلط)
    questions.sort((a, b) => (a.order || 0) - (b.order || 0));
    
    examData.questions = questions;
    
    console.log('✅ تم تحميل الأسئلة بدون خلط:', questions.length, 'سؤال');
    
    return examData;
    
  } catch (error) {
    console.error('Error in getExamQuestions:', error);
    throw error;
  }
}

// دالة حفظ النتائج - معدلة
function submitExamResults(resultData) {
  try {
    const sheet = SpreadsheetApp.openById('YOUR_SHEET_ID').getSheetByName('Results');
    const timestamp = new Date();
    
    // تحويل إجابات الطالب إلى تنسيق يمكن تخزينه
    const answersString = JSON.stringify(resultData.answers);
    
    const newRow = [
      timestamp,
      resultData.studentId,
      resultData.examId,
      resultData.score,
      resultData.totalScore,
      resultData.timeSpent,
      answersString,
      resultData.warningCount || 0,
      resultData.terminated || false
    ];
    
    sheet.appendRow(newRow);
    
    return { success: true, message: 'تم حفظ النتيجة بنجاح' };
    
  } catch (error) {
    Logger.log('Error in submitExamResults: ' + error.toString());
    return { success: false, message: 'فشل في حفظ النتيجة: ' + error.message };
  }
}

// دالة التحقق من الإجابات - جديدة
function verifyAnswers(examId, studentAnswers) {
  try {
    const examData = getExamQuestions(examId, 'temp');
    let score = 0;
    let details = [];
    
    examData.questions.forEach((question, index) => {
      const questionId = question.id || `q${index}`;
      const studentAnswer = studentAnswers[questionId];
      const isCorrect = studentAnswer === question.correctAnswer;
      
      if (isCorrect) {
        score += question.points || 1;
      }
      
      details.push({
        questionId: questionId,
        questionText: question.text,
        studentAnswer: studentAnswer,
        correctAnswer: question.correctAnswer,
        isCorrect: isCorrect,
        points: question.points || 1
      });
    });
    
    return {
      success: true,
      score: score,
      totalScore: examData.totalScore,
      details: details
    };
    
  } catch (error) {
    return { success: false, message: error.message };
  }
}
function getAvailableExamsForStudentFixed(studentId) {
  try {
    console.log('🎯 جلب الاختبارات للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // التأكد من وجود الأوراق
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet || examsSheet.getLastRow() <= 1) {
      console.log('⚠️ لا توجد اختبارات في النظام');
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentClass = studentData.studentClass || 'أ';
    
    console.log('👤 بيانات الطالب:', { 
      studentId: studentId,
      studentClass: studentClass,
      studentName: studentData.name 
    });
    
    // جلب جميع الاختبارات
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    console.log('📊 عدد الاختبارات في النظام:', examsData.length - 1);
    
    const now = new Date();
    const availableExams = [];
    
    // جلب نتائج الطالب السابقة
    let previousResults = {};
    if (resultsSheet && resultsSheet.getLastRow() > 1) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      
      for (let i = 1; i < resultsData.length; i++) {
        const resultStudentId = resultsData[i][1]; // العمود B - الرقم الجامعي
        const resultExamId = resultsData[i][2]; // العمود C - معرف الاختبار
        
        if (resultStudentId == studentId) {
          previousResults[resultExamId] = true;
        }
      }
    }
    
    console.log('📝 الاختبارات السابقة للطالب:', Object.keys(previousResults).length);
    
    // فحص كل اختبار
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[0]; // العمود A - معرف الاختبار
      const examName = exam[1] || 'غير معروف'; // العمود B - اسم الاختبار
      const examSubject = exam[2] || 'غير محدد'; // العمود C - المادة
      const examClass = exam[3] || 'all'; // العمود D - الفئة المستهدفة
      const duration = exam[4] || 30; // العمود E - المدة
      const totalScore = exam[5] || 100; // العمود F - الدرجة النهائية
      const startDate = new Date(exam[6]); // العمود G - تاريخ البدء
      const endDate = new Date(exam[7]); // العمود H - تاريخ الانتهاء
      const status = exam[9] || 'inactive'; // العمود J - الحالة
      
      // تسجيل تفاصيل الاختبار للفحص
      console.log(`🔍 فحص الاختبار ${i}:`, {
        id: examId,
        name: examName,
        class: examClass,
        status: status,
        startDate: startDate,
        endDate: endDate,
        now: now
      });
      
      // التحقق من الشروط
      const isActive = status === 'active' || status === 'نشط';
      const isInTime = now >= startDate && now <= endDate;
      const isForStudentClass = examClass === 'all' || examClass === studentClass;
      const notTakenBefore = !previousResults[examId];
      
      console.log(`✅ شروط الاختبار ${i}:`, {
        isActive, isInTime, isForStudentClass, notTakenBefore
      });
      
      if (isActive && isInTime && isForStudentClass && notTakenBefore) {
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: examName,
          subject: examSubject,
          targetClass: examClass,
          duration: duration,
          totalScore: totalScore,
          questionsCount: questionsCount,
          status: 'available',
          startDate: startDate,
          endDate: endDate
        });
        
        console.log('🎯 اختبار متاح:', availableExams[availableExams.length - 1]);
      }
    }
    
    console.log('✅ الاختبارات المتاحة النهائية:', availableExams.length);
    return availableExams;
    
  } catch (error) {
    console.error('❌ Error in getAvailableExamsForStudentFixed:', error);
    return [];
  }
}
// دالة مساعدة للعثور على فهرس العمود
function findColumnIndex(headers, possibleNames) {
  for (let i = 0; i < headers.length; i++) {
    const header = headers[i] ? headers[i].toString().trim().toLowerCase() : '';
    for (const name of possibleNames) {
      if (header.includes(name.toLowerCase())) {
        return i;
      }
    }
  }
  return 0;
}
// دالة محسنة لجلب الاختبارات المتاحة للطالب
function getAvailableExamsForStudent(studentId) {
  try {
    console.log('🎯 جلب الاختبارات المتاحة للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // التأكد من وجود الأوراق
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet || examsSheet.getLastRow() <= 1) {
      console.log('⚠️ لا توجد اختبارات في النظام');
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentClass = studentData.studentClass || 'أ';
    
    console.log('👤 بيانات الطالب:', { 
      studentId: studentId,
      studentClass: studentClass,
      studentName: studentData.name 
    });
    
    // جلب جميع الاختبارات
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    console.log('📊 عدد الاختبارات في النظام:', examsData.length - 1);
    
    const now = new Date();
    const availableExams = [];
    
    // جلب نتائج الطالب السابقة
    let previousResults = {};
    if (resultsSheet && resultsSheet.getLastRow() > 1) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = findColumnIndex(resultHeaders, ['الرقم_الجامعي', 'الرقم']);
      const examIdIndex = findColumnIndex(resultHeaders, ['معرف_الاختبار', 'معرف']);
      const scoreIndex = findColumnIndex(resultHeaders, ['الدرجة']);
      const dateIndex = findColumnIndex(resultHeaders, ['تاريخ_الإجراء']);
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          previousResults[resultsData[i][examIdIndex]] = {
            score: resultsData[i][scoreIndex],
            date: resultsData[i][dateIndex]
          };
        }
      }
    }
    
    console.log('📝 الاختبارات السابقة للطالب:', Object.keys(previousResults).length);
    
    // البحث عن مواقع الأعمدة
    const idIndex = findColumnIndex(headers, ['معرف_الاختبار', 'معرف']);
    const nameIndex = findColumnIndex(headers, ['اسم_الاختبار', 'اسم']);
    const subjectIndex = findColumnIndex(headers, ['المادة']);
    const classIndex = findColumnIndex(headers, ['الفئة_المستهدفة', 'الفئة']);
    const durationIndex = findColumnIndex(headers, ['المدة']);
    const scoreIndex = findColumnIndex(headers, ['الدرجة_النهائية', 'الدرجة']);
    const startIndex = findColumnIndex(headers, ['تاريخ_البدء', 'البدء']);
    const endIndex = findColumnIndex(headers, ['تاريخ_الانتهاء', 'الانتهاء']);
    const statusIndex = findColumnIndex(headers, ['الحالة']);
    
    // فحص كل اختبار
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[idIndex] || ''; // معرف الاختبار
      const examName = exam[nameIndex] || 'غير معروف'; // اسم الاختبار
      const examSubject = exam[subjectIndex] || 'غير محدد'; // المادة
      const examClass = exam[classIndex] || 'all'; // الفئة المستهدفة
      const duration = exam[durationIndex] || 30; // المدة
      const totalScore = exam[scoreIndex] || 100; // الدرجة النهائية
      const startDate = new Date(exam[startIndex]); // تاريخ البدء
      const endDate = new Date(exam[endIndex]); // تاريخ الانتهاء
      const status = exam[statusIndex] || 'inactive'; // الحالة
      
      // التحقق من الشروط
      const isActive = status === 'active' || status === 'نشط' || status === 'مفعل';
      const isInTime = now >= startDate && now <= endDate;
      const isForStudentClass = examClass === 'all' || examClass === studentClass || !examClass || examClass === '';
      const notTakenBefore = !previousResults[examId];
      
      console.log(`🔍 فحص الاختبار ${i}:`, {
        name: examName,
        isActive, isInTime, isForStudentClass, notTakenBefore
      });
      
      if (isActive && isInTime && isForStudentClass && notTakenBefore) {
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: examName,
          subject: examSubject,
          targetClass: examClass,
          duration: duration,
          totalScore: totalScore,
          questionsCount: questionsCount,
          status: 'available',
          startDate: startDate,
          endDate: endDate
        });
      } else if (previousResults[examId]) {
        // إضافة الاختبارات المكتملة للعرض فقط
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: examName,
          subject: examSubject,
          targetClass: examClass,
          duration: duration,
          totalScore: totalScore,
          questionsCount: questionsCount,
          status: 'completed',
          previousScore: previousResults[examId].score,
          previousDate: previousResults[examId].date
        });
      }
    }
    
    console.log('✅ الاختبارات المتاحة النهائية:', availableExams.length);
    return availableExams;
    
  } catch (error) {
    console.error('❌ Error in getAvailableExamsForStudent:', error);
    return [];
  }
}
// دالة لإنشاء الأوراق تلقائياً إذا لم تكن موجودة
function initializeExamSheets() {
  try {
    console.log('🔧 بدء تهيئة أوراق الاختبارات...');
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء ورقة الاختبارات إذا لم تكن موجودة
    let examsSheet = ss.getSheetByName('الاختبارات');
    if (!examsSheet) {
      console.log('📝 إنشاء ورقة الاختبارات الجديدة...');
      examsSheet = ss.insertSheet('الاختبارات');
      const headers = [
        'معرف_الاختبار', 'اسم_الاختبار', 'المادة', 'الفئة_المستهدفة', 
        'المدة', 'الدرجة_النهائية', 'تاريخ_البدء', 'تاريخ_الانتهاء',
        'الوصف', 'الحالة', 'تاريخ_الإنشاء', 'عدد_الأسئلة'
      ];
      examsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // تنسيق الورقة
      examsSheet.setFrozenRows(1);
      examsSheet.getRange(1, 1, 1, headers.length)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      examsSheet.autoResizeColumns(1, headers.length);
      
      console.log('✅ تم إنشاء ورقة الاختبارات');
    }
    
    // إنشاء ورقة الأسئلة إذا لم تكن موجودة
    let questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    if (!questionsSheet) {
      console.log('📝 إنشاء ورقة الأسئلة الجديدة...');
      questionsSheet = ss.insertSheet('أسئلة_الاختبارات');
      const headers = [
        'معرف_الاختبار', 'رقم_السؤال', 'نص_السؤال', 'الخيارات',
        'الإجابة_الصحيحة', 'النقاط'
      ];
      questionsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // تنسيق الورقة
      questionsSheet.setFrozenRows(1);
      questionsSheet.getRange(1, 1, 1, headers.length)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      questionsSheet.autoResizeColumns(1, headers.length);
      
      console.log('✅ تم إنشاء ورقة الأسئلة');
    }
    
    // إنشاء ورقة النتائج إذا لم تكن موجودة
    let resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    if (!resultsSheet) {
      console.log('📝 إنشاء ورقة النتائج الجديدة...');
      resultsSheet = ss.insertSheet('نتائج_الاختبارات');
      const headers = [
        'معرف_النتيجة', 'الرقم_الجامعي', 'معرف_الاختبار', 'اسم_الاختبار',
        'الدرجة', 'الدرجة_النهائية', 'تاريخ_الإجراء', 'الوقت_المستغرق',
        'الإجابات', 'المادة', 'اسم_الطالب'
      ];
      resultsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // تنسيق الورقة
      resultsSheet.setFrozenRows(1);
      resultsSheet.getRange(1, 1, 1, headers.length)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      resultsSheet.autoResizeColumns(1, headers.length);
      
      console.log('✅ تم إنشاء ورقة النتائج');
    }
    
    return {
      success: true,
      message: "✅ تم تهيئة جميع أوراق النظام بنجاح"
    };
    
  } catch (error) {
    console.error('❌ Error in initializeExamSheets:', error);
    return {
      success: false,
      message: "❌ حدث خطأ أثناء التهيئة: " + error.message
    };
  }
}
// دالة التحقق من تسجيل دخول الطالب للاختبارات
function verifyStudentLogin(studentId, password) {
  try {
    console.log('🔐 التحقق من تسجيل دخول الطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      return { success: false, message: "❌ ورقة الطلاب غير موجودة" };
    }
    
    const data = mainSheet.getDataRange().getValues();
    
    // البحث عن الطالب
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowId = row[0] ? row[0].toString().trim() : ''; // العمود A - الرقم الجامعي
      const rowPassword = row[1] ? row[1].toString().trim() : ''; // العمود B - كلمة السر
      
      if (rowId === studentId && rowPassword === password) {
        // بناء الاسم الثلاثي
        const firstName = row[2] || '';
        const fatherName = row[3] || '';
        const motherName = row[4] || '';
        const studentName = `${firstName} ${fatherName} ${motherName}`.trim();
        
        return {
          success: true,
          studentName: studentName,
          message: "تم تسجيل الدخول بنجاح"
        };
      }
    }
    
    return { success: false, message: "❌ الرقم الجامعي أو كلمة السر غير صحيحة" };
    
  } catch (error) {
    console.error('Error in verifyStudentLogin:', error);
    return { success: false, message: "حدث خطأ أثناء تسجيل الدخول: " + error.message };
  }
}
// دالة محسنة لجلب الاختبارات المتاحة مع تفاصيل أكثر
function getAvailableExamsDetailed(studentId) {
  try {
    console.log('🎯 جلب الاختبارات المتاحة للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // التأكد من وجود الأوراق
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet || examsSheet.getLastRow() <= 1) {
      console.log('⚠️ لا توجد اختبارات في النظام');
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentClass = studentData.studentClass || 'أ';
    
    console.log('👤 بيانات الطالب:', { 
      studentId: studentId,
      studentClass: studentClass,
      studentName: studentData.name 
    });
    
    // جلب جميع الاختبارات
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    console.log('📊 عدد الاختبارات في النظام:', examsData.length - 1);
    
    const now = new Date();
    const availableExams = [];
    
    // جلب نتائج الطالب السابقة
    let previousResults = {};
    if (resultsSheet && resultsSheet.getLastRow() > 1) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = findColumnIndex(resultHeaders, ['الرقم_الجامعي', 'الرقم']);
      const examIdIndex = findColumnIndex(resultHeaders, ['معرف_الاختبار', 'معرف']);
      const scoreIndex = findColumnIndex(resultHeaders, ['الدرجة']);
      const dateIndex = findColumnIndex(resultHeaders, ['تاريخ_الإجراء']);
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          previousResults[resultsData[i][examIdIndex]] = {
            score: resultsData[i][scoreIndex],
            date: resultsData[i][dateIndex]
          };
        }
      }
    }
    
    console.log('📝 الاختبارات السابقة للطالب:', Object.keys(previousResults).length);
    
    // فحص كل اختبار
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[0] || ''; // العمود A - معرف الاختبار
      const examName = exam[1] || 'غير معروف'; // العمود B - اسم الاختبار
      const examSubject = exam[2] || 'غير محدد'; // العمود C - المادة
      const examClass = exam[3] || 'all'; // العمود D - الفئة المستهدفة
      const duration = exam[4] || 30; // العمود E - المدة
      const totalScore = exam[5] || 100; // العمود F - الدرجة النهائية
      const startDate = new Date(exam[6]); // العمود G - تاريخ البدء
      const endDate = new Date(exam[7]); // العمود H - تاريخ الانتهاء
      const status = exam[9] || 'inactive'; // العمود J - الحالة
      
      // التحقق من الشروط
      const isActive = status === 'active';
      const isInTime = now >= startDate && now <= endDate;
      const isForStudentClass = examClass === 'all' || examClass === studentClass;
      const notTakenBefore = !previousResults[examId];
      
      if (isActive && isInTime && isForStudentClass && notTakenBefore) {
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: examName,
          subject: examSubject,
          targetClass: examClass,
          duration: duration,
          totalScore: totalScore,
          questionsCount: questionsCount,
          status: 'available',
          startDate: startDate,
          endDate: endDate
        });
      } else if (previousResults[examId]) {
        // إضافة الاختبارات المكتملة للعرض فقط
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: examName,
          subject: examSubject,
          targetClass: examClass,
          duration: duration,
          totalScore: totalScore,
          questionsCount: questionsCount,
          status: 'completed',
          previousScore: previousResults[examId].score,
          previousDate: previousResults[examId].date
        });
      }
    }
    
    console.log('✅ الاختبارات المتاحة النهائية:', availableExams.length);
    return availableExams;
    
  } catch (error) {
    console.error('❌ Error in getAvailableExamsDetailed:', error);
    return [];
  }
}
// دالة لجلب عدد أسئلة الاختبار
function getExamQuestionsCount(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    
    if (!questionsSheet) {
      return 0;
    }
    
    const questionsData = questionsSheet.getDataRange().getValues();
    const headers = questionsData[0];
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 0;
    
    let count = 0;
    
    for (let i = 1; i < questionsData.length; i++) {
      if (questionsData[i][examIdIndex] == examId) {
        count++;
      }
    }
    
    return count;
    
  } catch (error) {
    console.error('Error in getExamQuestionsCount:', error);
    return 0;
  }
}

function saveAttendanceAndRegisterAbsence(e) {
  try {
    console.log('بدء حفظ الحضور وتسجيل الإنذارات...');
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // استخراج المعلمات بشكل صحيح
    var attendanceData = [];
    try {
      if (e.parameter && e.parameter.attendanceData) {
        attendanceData = JSON.parse(e.parameter.attendanceData);
      } else if (e.attendanceData) {
        attendanceData = JSON.parse(e.attendanceData);
      }
    } catch (parseError) {
      console.error('خطأ في تحليل JSON:', parseError);
      return {
        success: false,
        message: "خطأ في تنسيق البيانات: " + parseError.message
      };
    }
    
    var course = e.parameter ? e.parameter.course : e.course;
    var classGroup = e.parameter ? e.parameter.classGroup : e.classGroup;
    var endSession = e.parameter ? (e.parameter.endSession === 'true') : e.endSession;
    var markAbsentOnly = e.parameter ? (e.parameter.markAbsentOnly === 'true') : e.markAbsentOnly;
    
    console.log('بيانات الحضور بعد التحليل:', attendanceData);
    console.log('المادة:', course);
    console.log('الفئة:', classGroup);
    console.log('إنهاء الجلسة:', endSession);
    console.log('تسجيل الغياب فقط للمحددين:', markAbsentOnly);
    
    // 1. حفظ بيانات الحضور في ورقة الحضور
    var attendanceResult = saveAttendanceToSheet(attendanceData, course, classGroup);
    if (!attendanceResult.success) {
      return attendanceResult;
    }
    
    // 2. تسجيل الإنذارات بناءً على الخيار المحدد
    var absenceResult = null;
    
    if (markAbsentOnly) {
      // ✅ الحالة الجديدة: تسجيل الإنذارات للطلاب المحددين كغائبين فقط
      var absentStudentsData = attendanceData.filter(record => record.status === 'absent');
      var absentStudents = absentStudentsData.map(student => ({
          id: student.id,
          name: student.name
      }));
      
      absenceResult = registerAbsenceForSpecificStudents(absentStudents, course, classGroup);
      
    } else if (endSession) {
      // الحالة القديمة: تسجيل الإنذارات لجميع الطلاب غير الحاضرين
      var presentStudentIds = attendanceData.map(record => record.id.toString());
      absenceResult = registerAbsenceForMarkedStudents(classGroup, course, presentStudentIds);
    }
    
    // 3. إنشاء ملف Excel
    var excelResult = createAttendanceExcelFile(attendanceData, course, classGroup);
    
    return {
      success: true,
      message: "تم حفظ البيانات بنجاح",
      excelUrl: excelResult.url,
      recordsCount: attendanceData.length,
      course: course,
      class: classGroup,
      absenceReport: absenceResult
    };
    
  } catch (error) {
    console.error('خطأ في saveAttendanceAndRegisterAbsence:', error);
    return {
      success: false,
      message: "حدث خطأ: " + error.message
    };
  }
}

// دالة لتسجيل إنذارات الغياب لطلاب محددين فقط
function registerAbsenceForSpecificStudents(absentStudents, course, classGroup) {
    try {
        console.log('تسجيل إنذارات غياب لطلاب محددين:', absentStudents.length);
        
        if (absentStudents.length > 0) {
            var warningsAdded = addAbsenceWarningsToSheet(absentStudents, course, classGroup);
            console.log('تم تسجيل ' + warningsAdded + ' إنذار غياب');
            
            return {
                absentCount: absentStudents.length,
                message: "تم تسجيل " + absentStudents.length + " إنذار غياب",
                absentStudents: absentStudents,
                warningsAdded: warningsAdded
            };
        }
        
        return {
            absentCount: 0,
            message: "لا يوجد طلاب محددين كغائبين",
            absentStudents: []
        };
        
    } catch (error) {
        console.error('خطأ في registerAbsenceForSpecificStudents:', error);
        return {
            absentCount: 0,
            message: "خطأ في تسجيل الإنذارات: " + error.message,
            absentStudents: []
        };
    }
}

// دالة مساعدة موجودة مسبقاً (تأكد من وجودها)
function addAbsenceWarningsToSheet(absentStudents, course, classGroup) {
    try {
        var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
        var warningsSheet = ss.getSheetByName('الانذارات');
        
        // إنشاء ورقة الإنذارات إذا لم تكن موجودة
        if (!warningsSheet) {
            warningsSheet = ss.insertSheet('الانذارات');
            var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ'];
            warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
            warningsSheet.setFrozenRows(1);
        }
        
        var currentDate = new Date();
        var formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm');
        var newWarnings = [];
        
        absentStudents.forEach(function(student) {
            var warning = [
                student.id,
                student.name,
                'انذار غياب',
                'غياب',
                'غياب غير مبرر - ' + course,
                formattedDate
            ];
            newWarnings.push(warning);
        });
        
        // إضافة الإنذارات إلى الورقة
        if (newWarnings.length > 0) {
            var lastRow = warningsSheet.getLastRow();
            warningsSheet.getRange(lastRow + 1, 1, newWarnings.length, newWarnings[0].length)
                .setValues(newWarnings);
            
            console.log('تم إضافة ' + newWarnings.length + ' إنذار إلى ورقة الإنذارات');
            return newWarnings.length;
        }
        
        return 0;
        
    } catch (error) {
        console.error('خطأ في addAbsenceWarningsToSheet:', error);
        throw error;
    }
}
// دالة لتسجيل إنذارات الغياب للطلاب المحددين فقط
function registerAbsenceForMarkedStudents(classGroup, course, presentStudentIds) {
  try {
    console.log('بدء تسجيل إنذارات الغياب للطلاب المحددين...');
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب جميع الطلاب في الفئة
    var allStudents = getStudentsByClass(classGroup);
    console.log('الطلاب في الفئة ' + classGroup + ': ' + allStudents.length);
    
    // تحديد الطلاب الغائبين (الذين ليسوا في قائمة الحاضرين)
    var absentStudents = allStudents.filter(function(student) {
      return !presentStudentIds.includes(student.id.toString());
    });
    
    console.log('الطلاب الغائبين: ' + absentStudents.length);
    
    // تسجيل الإنذارات إذا كان هناك غياب
    if (absentStudents.length > 0) {
      var warningsAdded = addAbsenceWarningsToSheet(absentStudents, course, classGroup);
      console.log('تم تسجيل ' + warningsAdded + ' إنذار غياب');
      
      return {
        absentCount: absentStudents.length,
        message: "تم تسجيل " + absentStudents.length + " إنذار غياب تلقائي",
        absentStudents: absentStudents,
        warningsAdded: warningsAdded
      };
    }
    
    return {
      absentCount: 0,
      message: "لا يوجد غياب - جميع الطلاب حاضرون",
      absentStudents: []
    };
    
  } catch (error) {
    console.error('خطأ في registerAbsenceForMarkedStudents:', error);
    return {
      absentCount: 0,
      message: "خطأ في تسجيل الإنذارات: " + error.message,
      absentStudents: []
    };
  }
}
// دالة جديدة لتسجيل الغياب للطلاب المحددين فقط
function markSelectedAbsent() {
  // تم حذف منطق الواجهة (client-side) من هنا.
  // هذه الدالة كانت تحتوي رمزًا للواجهة (DOM) ولا تنتمي إلى سكربت الخادم.
  // إذا احتجت أن تنفذ تسجيل إنذارات للطلاب المحددين من الواجهة، ضع هذه المنطق في ملف HTML/JS الخاص بالواجهة واستدعِ الدالة الخادمية `registerAbsenceForSpecificStudents`.
}
// تسجيل حضور طالب يدوياً - النسخة النهائية المحسنة
function markAttendanceManually() {
  // دالة تسجيل الحضور اليدوي كانت تحتوي منطق واجهة غير مناسب هنا.
  // احتفظ بالواجهة في ملفات HTML/JS، واستدعِ دوال الخادم المناسبة عبر `google.script.run` عند الحاجة.
}
function showMainPage(message = '') {
  var template = HtmlService.createTemplateFromFile('index');
  template.message = message;
  template.lastUpdated = getLastUpdated();
  
  var htmlOutput = template.evaluate()
    .setTitle('بوابة الطالب - المعهد التقاني لطب الأسنان')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .addMetaTag('og:title', 'بوابة الطالب - المعهد التقاني لطب الأسنان')
    .addMetaTag('og:description', 'نظام متابعة الطلاب الإلكتروني - قسم تعويضات الأسنان - جامعة اللاذقية')
    .addMetaTag('og:image', 'https://drive.google.com/thumbnail?id=1WBYFxtmLUfuREUY1H5Uso5ltomjshWlq&sz=w1000')
    .addMetaTag('og:url', getUrl())
    .addMetaTag('og:type', 'website')
    .addMetaTag('og:site_name', 'المعهد التقاني لطب الأسنان')
    .addMetaTag('twitter:card', 'summary_large_image')
    .addMetaTag('twitter:title', 'بوابة الطالب - المعهد التقاني لطب الأسنان')
    .addMetaTag('twitter:description', 'نظام متابعة الطلاب الإلكتروني - قسم تعويضات الأسنان')
    .addMetaTag('twitter:image', 'https://drive.google.com/thumbnail?id=1WBYFxtmLUfuREUY1H5Uso5ltomjshWlq&sz=w1000');
    
  return htmlOutput;
}

function getUrl() {
  return ScriptApp.getService().getUrl();
}
function getLastUpdated() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var lastUpdated = scriptProperties.getProperty('lastUpdated');
  if (!lastUpdated) {
    lastUpdated = new Date().toISOString();
    scriptProperties.setProperty('lastUpdated', lastUpdated);
  }
  return new Date(lastUpdated).toLocaleDateString('ar-EG', {
    weekday: 'long',
    year: 'numeric',
    month: 'long',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
}
function handleBackupRequest(e) {
  if (e.parameter.subAction === 'create') {
    var result = createBackup();
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  if (e.parameter.subAction === 'list') {
    var backups = listBackups();
    return ContentService.createTextOutput(JSON.stringify(backups))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  if (e.parameter.subAction === 'schedule') {
    scheduleDailyBackup();
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: "تم جدولة النسخ الاحتياطي اليومي بنجاح"
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function showAdminPanel(message) {
var template = HtmlService.createTemplateFromFile('admin');
template.message = message || '';
template.lastUpdated = getLastUpdated();
return template.evaluate()
.setTitle('لوحة تحكم المشرفين')
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function isAdmin(username, password) {
var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
var adminSheet = ss.getSheetByName('المشرفين');
if (!adminSheet) {
// Fallback to default admin if sheet doesn't exist
return username === 'admin' && password === 'admin123';
}
var adminData = adminSheet.getDataRange().getValues();
for (var i = 0; i < adminData.length; i++) {
if (adminData[i][0] === username && adminData[i][1] === password) {
return true;
}
}
return false;
}
function showEditModal(studentId) {
  // تم إزالة تنفيذ الواجهة من سكربت الخادم. هذه الدالة يجب أن تكون في ملف HTML/JS للواجهة.
}
function getGradesForSheet(ss, sheetName, studentId, expectedLength) {
  try {
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      console.error("الورقة غير موجودة:", sheetName);
      return Array(expectedLength).fill('');
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // إرجاع جميع القيم بعد العمود الأول مع ضمان الطول المطلوب
        var grades = data[i].slice(1, expectedLength + 1);
        
        // تحويل القيم الفارغة إلى ''
        return grades.map(function(item) {
          return item === '' ? '' : item;
        });
      }
    }
    
    console.error("لم يتم العثور على الطالب في الورقة:", sheetName, "الرقم الجامعي:", studentId);
    return Array(expectedLength).fill('');
  } catch (error) {
    console.error("Error in getGradesForSheet:", error);
    return Array(expectedLength).fill('');
  }
}
// دالة لجلب جميع الإنذارات
function getAllWarnings() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    if (!warningsSheet) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: "ورقة الإنذارات غير موجودة",
        data: []
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var data = warningsSheet.getDataRange().getValues();
    var warnings = [];
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        var warning = {
          id: data[i][0], // الرقم الجامعي
          studentId: data[i][0],
          studentName: data[i][1] || '',
          type: data[i][2] || 'انذار',
          reason: data[i][3] || '',
          details: data[i][4] || '',
          date: data[i][5] || new Date()
        };
        warnings.push(warning);
      }
    }
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: "تم جلب بيانات الإنذارات بنجاح",
      data: warnings
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error("Error in getAllWarnings:", error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: "حدث خطأ أثناء جلب بيانات الإنذارات: " + error.message,
      data: []
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// دالة لإضافة إنذار جديد
function addWarning(e) {
  try {
    // تسجيل بيانات الطلب للتحقق منها
    console.log("معلمات الطلب:", JSON.stringify(e));
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    // إنشاء الورقة إذا لم تكن موجودة
    if (!warningsSheet) {
      warningsSheet = ss.insertSheet('الانذارات');
      var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ', 'تم الإرسال'];
      warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      warningsSheet.setFrozenRows(1);
    }
    
    // استخراج المعلمات بشكل آمن
    var studentId = e.parameter.studentId || e.parameter['studentId'];
    var warningType = e.parameter.warningType || e.parameter['warningType'];
    var warningReason = e.parameter.warningReason || e.parameter['warningReason'];
    var warningDetails = e.parameter.warningDetails || e.parameter['warningDetails'];
    var warningDate = e.parameter.warningDate || e.parameter['warningDate'] || new Date();
    var sendEmailFlag = e.parameter.sendEmail || e.parameter['sendEmail'];
    
    // جلب اسم الطالب والبريد الإلكتروني
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var studentName = '';
    var studentEmail = '';
    
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId) {
        studentName = mainData[i][2] || 'غير معروف';
        studentEmail = mainData[i][5] || '';
        break;
      }
    }
    
    // التحقق من وجود الطالب
    if (!studentName) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: "❌ لم يتم العثور على الطالب بالرقم الجامعي المحدد"
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var sendEmail = (sendEmailFlag === 'true' || sendEmailFlag === 'on');
    var emailSent = 'لا';
    
    // إرسال البريد الإلكتروني إذا طلب المستخدم ذلك وكان البريد متوفراً
    if (sendEmail && studentEmail && isValidEmail(studentEmail)) {
      var emailResult = sendWarningEmail(studentEmail, studentName, studentId, 
                                        warningType, warningReason, warningDetails);
      emailSent = emailResult ? 'نعم' : 'فشل الإرسال';
    } else if (sendEmail && !studentEmail) {
      console.log("لا يوجد بريد إلكتروني للطالب:", studentId);
    }
    
    // إضافة الإنذار
    var newWarning = [
      studentId,
      studentName,
      warningType,
      warningReason,
      warningDetails,
      warningDate,
      emailSent
    ];
    
    warningsSheet.appendRow(newWarning);
    
    // تسجيل الإجراء في السجل
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'إضافة إنذار',
      studentId,
      studentName,
      `تم إضافة إنذار ${warningType} بسبب: ${warningReason}`,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: "تم إضافة الإنذار بنجاح" + 
               (sendEmail ? (emailSent === 'نعم' ? " وإرسال الإشعار للطالب" : " ولكن فشل إرسال الإشعار") : "")
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error("Error in addWarning:", error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: "حدث خطأ أثناء إضافة الإنذار: " + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
// دالة لإرسال بريد الإنذار
function sendWarningEmail(email, studentName, studentId, warningType, warningReason, warningDetails) {
  try {
    // التحقق من صحة البريد الإلكتروني
    if (!email || !isValidEmail(email)) {
      console.error("البريد الإلكتروني غير صالح:", email);
      return false;
    }
    
    // التأكد من أن جميع البيانات موجودة
    if (!warningType) warningType = "تحذير";
    if (!warningReason) warningReason = "غير محدد";
    if (!warningDetails) warningDetails = "لا توجد تفاصيل إضافية";
    
    var subject = `تحذير ${warningType} - بوابة الطالب - المعهد التقاني لطب الأسنان`;
    
    var body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #fff9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #e74c3c; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة المتابعة الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05); border: 2px solid #e74c3c;">
        <div style="text-align: center; margin-bottom: 20px;">
          <span style="font-size: 48px; color: #e74c3c;">⚠️</span>
          <h3 style="color: #e74c3c; margin-top: 10px;">تنبيه: لقد تلقيت إنذاراً</h3>
        </div>
        
        <div style="background: #fff5f5; padding: 15px; border-radius: 8px; margin: 20px 0;">
          <p style="margin: 0; font-weight: bold; color: #e74c3c;">تفاصيل الإنذار</p>
          <hr style="border: none; border-top: 1px solid #ffcccc; margin: 10px 0;">
          <p style="margin: 5px 0;"><strong>الاسم:</strong> ${studentName || "غير معروف"}</p>
          <p style="margin: 5px 0;"><strong>الرقم الجامعي:</strong> ${studentId || "غير معروف"}</p>
          <p style="margin: 5px 0;"><strong>نوع الإنذار:</strong> ${warningType}</p>
          <p style="margin: 5px 0;"><strong>السبب:</strong> ${warningReason}</p>
          <p style="margin: 5px 0;"><strong>التفاصيل:</strong> ${warningDetails}</p>
          <p style="margin: 5px 0;"><strong>التاريخ:</strong> ${new Date().toLocaleDateString('ar-EG')}</p>
        </div>
        
        <div style="background: #fffaf0; padding: 15px; border-radius: 8px; margin: 20px 0; border: 1px solid #ffeaa7;">
          <p style="margin: 0; font-weight: bold; color: #e67e22;">إجراء مطلوب</p>
          <hr style="border: none; border-top: 1px solid #ffeaa7; margin: 10px 0;">
          <p style="margin: 5px 0;">يرجى مراجعة إدارة المعهد خلال 3 أيام عمل لمناقشة هذا الإنذار.</p>
          <p style="margin: 5px 0;">عدم المراجعة قد يؤدي إلى إجراءات تأديبية إضافية.</p>
        </div>
        
        <p style="text-align: center; color: #666; margin-top: 30px;">
          هذا البريد إلكتروني تم إنشاؤه تلقائياً، يرجى عدم الرد عليه.
        </p>
      </div>
      
      <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
        <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان - جميع الحقوق محفوظة</p>
      </div>
    </div>
    `;
    
    // إضافة محاولة إضافية مع تأخير
    try {
      MailApp.sendEmail({
        to: email,
        subject: subject,
        htmlBody: body
      });
      
      // تسجيل عملية الإرسال بنجاح
      console.log("تم إرسال البريد الإلكتروني بنجاح إلى:", email);
      return true;
    } catch (emailError) {
      console.error("فشل إرسال البريد الإلكتروني:", emailError);
      // محاولة بديلة باستخدام GmailApp إذا كانت متاحة
      try {
        GmailApp.sendEmail(email, subject, "", {htmlBody: body});
        console.log("تم إرسال البريد باستخدام GmailApp إلى:", email);
        return true;
      } catch (gmailError) {
        console.error("فشل إرسال البريد باستخدام GmailApp:", gmailError);
        return false;
      }
    }
  } catch (error) {
    console.error("Error sending warning email:", error);
    return false;
  }
}

// دالة لجلب جميع الحالات الدراسية
function getAllStatus() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return {
        success: false,
        message: "ورقة الحالة الدراسية غير موجودة",
        data: []
      };
    }
    
    var data = statusSheet.getDataRange().getValues();
    var statusList = [];
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        // جلب اسم الطالب من ورقة الطلاب
        var mainSheet = ss.getSheetByName('الطلاب');
        var mainData = mainSheet.getDataRange().getValues();
        var studentName = '';
        
        for (var j = 0; j < mainData.length; j++) {
          if (mainData[j][0] == data[i][0]) {
            studentName = mainData[j][2];
            break;
          }
        }
        
        var status = {
          studentId: data[i][0],
          studentName: studentName,
          status: data[i][1] || '',
          year: data[i][2] || '',
          notes: data[i][3] || ''
        };
        statusList.push(status);
      }
    }
    
    return {
      success: true,
      message: "تم جلب بيانات الحالة الدراسية بنجاح",
      data: statusList
    };
  } catch (error) {
    console.error("Error in getAllStatus:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب بيانات الحالة الدراسية: " + error.message,
      data: []
    };
  }
}

// دالة لتحديث الحالة الدراسية
function updateStatus(e) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    // إنشاء الورقة إذا لم تكن موجودة
    if (!statusSheet) {
      statusSheet = ss.insertSheet('الحالة_الدراسية');
      var headers = ['الرقم الجامعي', 'الحالة', 'السنة', 'ملاحظات'];
      statusSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      statusSheet.setFrozenRows(1);
    }
    
    // جلب اسم الطالب
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var studentName = '';
    var studentEmail = '';
    
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == e.parameter.studentId) {
        studentName = mainData[i][2];
        studentEmail = mainData[i][5] || '';
        break;
      }
    }
    
    // البحث عن الطالب في ورقة الحالة الدراسية
    var statusData = statusSheet.getDataRange().getValues();
    var rowIndex = -1;
    
    for (var i = 1; i < statusData.length; i++) {
      if (statusData[i][0] == e.parameter.studentId) {
        rowIndex = i + 1;
        break;
      }
    }
    
    // تحديث أو إضافة الحالة الدراسية
    var newStatus = [
      e.parameter.studentId,
      e.parameter.studentStatus,
      e.parameter.studyYear,
      e.parameter.statusNotes || ''
    ];
    
    if (rowIndex > 0) {
      statusSheet.getRange(rowIndex, 1, 1, newStatus.length).setValues([newStatus]);
    } else {
      statusSheet.appendRow(newStatus);
    }
    
    // إرسال بريد إلكتروني إذا طلب المستخدم ذلك
    if (e.parameter.sendStatusEmail === 'true' || e.parameter.sendStatusEmail === 'on') {
      if (studentEmail) {
        sendStatusEmail(studentEmail, studentName, e.parameter.studentId, e.parameter.studentStatus, e.parameter.studyYear, e.parameter.statusNotes);
      }
    }
    
    // تسجيل الإجراء في السجل
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'تحديث الحالة الدراسية',
      e.parameter.studentId,
      studentName,
      `تم تحديث الحالة الدراسية إلى: ${e.parameter.studentStatus}`,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return {
      success: true,
      message: "تم تحديث الحالة الدراسية بنجاح" + (studentEmail ? " وإرسال الإشعار للطالب" : "")
    };
  } catch (error) {
    console.error("Error in updateStatus:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء تحديث الحالة الدراسية: " + error.message
    };
  }
}

// دالة لإرسال بريد الحالة الدراسية
function sendStatusEmail(email, studentName, studentId, status, year, notes) {
  try {
    var subject = `تحديث الحالة الدراسية - بوابة الطالب - المعهد التقاني لطب الأسنان`;
    
    // تحديد لون ونبرة البريد حسب الحالة
    var mainColor = '#4361ee'; // لون أساسي
    var statusColor = '#2ecc71'; // لون إيجابي افتراضي
    
    if (status.includes('محذر') || status.includes('مستبعد مؤقتاً')) {
      statusColor = '#f39c12'; // لون تحذير
    } else if (status.includes('مستبعد نهائياً')) {
      statusColor = '#e74c3c'; // لون خطر
    }
    
    var body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #f8f9fa;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: ${mainColor}; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة الطالب الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05); border-left: 4px solid ${statusColor};">
        <div style="text-align: center; margin-bottom: 20px;">
          <i class="fas fa-user-graduate" style="font-size: 48px; color: ${mainColor};"></i>
          <h3 style="color: ${mainColor}; margin-top: 10px;">تحديث الحالة الدراسية</h3>
        </div>
        
        <div style="background: #f8f9fa; padding: 15px; border-radius: 8px; margin: 20px 0;">
          <p style="margin: 0; font-weight: bold; color: ${mainColor}; text-align: center;">معلومات الطالب</p>
          <hr style="border: none; border-top: 1px solid #e9ecef; margin: 10px 0;">
          <p style="margin: 5px 0;"><strong>الاسم:</strong> ${studentName}</p>
          <p style="margin: 5px 0;"><strong>الرقم الجامعي:</strong> ${studentId}</p>
          <p style="margin: 5px 0;"><strong>الحالة الدراسية:</strong> <span style="color: ${statusColor}; font-weight: bold;">${status}</span></p>
          <p style="margin: 5px 0;"><strong>السنة الدراسية:</strong> ${year}</p>
          ${notes ? `<p style="margin: 5px 0;"><strong>ملاحظات:</strong> ${notes}</p>` : ''}
          <p style="margin: 5px 0;"><strong>تاريخ التحديث:</strong> ${new Date().toLocaleDateString('ar-EG')}</p>
        </div>
        
        <div style="background: #e8f5e9; padding: 15px; border-radius: 8px; margin: 20px 0; border: 1px solid #c8e6c9;">
          <p style="margin: 0; font-weight: bold; color: #2e7d32;">معلومات إضافية</p>
          <hr style="border: none; border-top: 1px solid #c8e6c9; margin: 10px 0;">
          <p style="margin: 5px 0;">لأي استفسارات حول حالتك الدراسية، يرجى مراجعة شعبة التسجيل في المعهد.</p>
        </div>
        
        <p style="text-align: center; color: #666; margin-top: 30px;">
          هذا البريد إلكتروني تم إنشاؤه تلقائياً، يرجى عدم الرد عليه.
        </p>
      </div>
      
      <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
        <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان - جميع الحقوق محفوظة</p>
      </div>
    </div>
    `;
    
    MailApp.sendEmail({
      to: email,
      subject: subject,
      htmlBody: body
    });
    
    return true;
  } catch (error) {
    console.error("Error sending status email:", error);
    return false;
  }
}
function showAdminDashboard(message) {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  // جلب بيانات الطلاب
  var mainSheet = ss.getSheetByName('الطلاب');
  var studentsData = mainSheet.getDataRange().getValues();
  // جلب قائمة المواد
  var subjectsSheet = ss.getSheetByName('أعمال_السنة');
  var subjects = subjectsSheet.getRange(1, 2, 1, subjectsSheet.getLastColumn()-1).getValues()[0];
  var template = HtmlService.createTemplateFromFile('admin-dashboard');
  
  // إضافة هذه السطور لتمرير اسم المستخدم الحالي
  var scriptProperties = PropertiesService.getScriptProperties();
  var currentUser = scriptProperties.getProperty('current_user') || 'المشرف المسؤول';
  template.currentUser = currentUser;
  
  template.students = studentsData.slice(1);
  template.headers = studentsData[0];
  template.subjects = subjects;
  template.lastUpdated = getLastUpdated();
  return template.evaluate()
    .setTitle('لوحة تحكم المشرفين')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function handleAdminLogin(e) {
  try {
    var username = e.parameter.username;
    var password = e.parameter.password;
    
    if (!isAdmin(username, password)) {
      return showAdminPanel('اسم المستخدم أو كلمة المرور غير صحيحة');
    }
    
    // تخزين اسم المستخدم في PropertiesService مع التحقق من النجاح
    var scriptProperties = PropertiesService.getScriptProperties();
    var success = scriptProperties.setProperty('current_user', username);
    if (!success) {
      throw new Error('فشل في تخزين اسم المستخدم');
    }
    
    return showAdminDashboard();
  } catch (error) {
    console.error('Error in handleAdminLogin:', error);
    return showAdminPanel('حدث خطأ أثناء تسجيل الدخول: ' + error.message);
  }
}
// دالة لإنشاء نسخة احتياطية من الملف
function createBackup() {
  try {
    // الحصول على جدول البيانات الرئيسي
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء اسم للنسخة الاحتياطية يتضمن التاريخ والوقت
    var date = new Date();
    var formattedDate = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd_HH-mm");
    var backupName = "نسخة احتياطية لبوابة الطالب - " + formattedDate;
    
    // إنشاء النسخة الاحتياطية في مجلد النسخ الاحتياطية
    var folder = getOrCreateBackupFolder();
    var backupFile = DriveApp.getFileById(ss.getId()).makeCopy(backupName, folder);
    
    // تسجيل عملية النسخ الاحتياطي
    logBackupOperation(backupName, backupFile.getUrl());
    
    return {
      success: true,
      message: "تم إنشاء النسخة الاحتياطية بنجاح: " + backupName,
      url: backupFile.getUrl()
    };
  } catch (error) {
    console.error("Error creating backup:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء إنشاء النسخة الاحتياطية: " + error.message
    };
  }
}

// دالة للحصول على مجلد النسخ الاحتياطية أو إنشائه إذا لم يكن موجوداً
function getOrCreateBackupFolder() {
  try {
    var folderName = "نسخ احتياطية - بوابة الطالب";
    var folders = DriveApp.getFoldersByName(folderName);
    
    if (folders.hasNext()) {
      var folder = folders.next();
      // تأكد من صلاحيات المجلد
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return folder;
    } else {
      var newFolder = DriveApp.createFolder(folderName);
      newFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return newFolder;
    }
  } catch (error) {
    console.error("Error in getOrCreateBackupFolder:", error);
    throw new Error("لا تمتلك الصلاحيات الكافية للوصول إلى Google Drive");
  }
}
function deleteBackup(backupId) {
  try {
    var file = DriveApp.getFileById(backupId);
    var fileName = file.getName();
    file.setTrashed(true);
    
    logBackupOperation(fileName, "تم حذف النسخة الاحتياطية");
    
    return {
      success: true,
      message: "تم حذف النسخة الاحتياطية بنجاح"
    };
  } catch (error) {
    console.error("Error deleting backup:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء حذف النسخة الاحتياطية"
    };
  }
}
// دالة لتسجيل عمليات النسخ الاحتياطي
function logBackupOperation(backupName, backupUrl) {
  var logSheet = setupLogSheet();
  var scriptProperties = PropertiesService.getScriptProperties();
  var currentUser = scriptProperties.getProperty('current_user') || 'بوابة';
  
  var logData = [
    new Date(),
    'إنشاء نسخة احتياطية',
    '',
    '',
    'تم إنشاء نسخة احتياطية: ' + backupName + ' - ' + backupUrl,
    currentUser
  ];
  
  logSheet.appendRow(logData);
}

// دالة لجدولة النسخ الاحتياطي اليومي
function scheduleDailyBackup() {
  // حذف أي محفزات موجودة مسبقاً
  deleteAllTriggers();
  
  // إنشاء محفز يومي في الساعة 2 صباحاً
  ScriptApp.newTrigger('createBackup')
    .timeBased()
    .atHour(2)
    .everyDays(1)
    .create();
}

// دالة لحذف جميع المحفزات
function deleteAllTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
}

// دالة للحصول على قائمة بالنسخ الاحتياطية المتاحة
function listBackups() {
  try {
    var folder = getOrCreateBackupFolder();
    var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
    var backups = [];
    
    while (files.hasNext()) {
      var file = files.next();
      backups.push({
        name: file.getName(),
        url: file.getUrl(),
        date: file.getDateCreated(),
        id: file.getId()
      });
    }
    
    // ترتيب النسخ من الأحدث إلى الأقدم
    backups.sort(function(a, b) {
      return b.date - a.date;
    });
    
    return backups;
  } catch (error) {
    console.error("Error in listBackups:", error);
    throw new Error("حدث خطأ أثناء جلب النسخ الاحتياطية: " + error.message);
  }
}
function getStudentData(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // إنشاء الاسم الثلاثي
        const fullName = data[i][2] + 
                        (data[i][3] ? ' ' + data[i][3] : '') + 
                        (data[i][4] ? ' ' + data[i][4] : '');
        
        return {
          password: data[i][1] || '',
          name: data[i][2] || '',
          fatherName: data[i][3] || '',
          lastName: data[i][4] || '',
          fullName: fullName,
          department: data[i][5] || '',
          phone: data[i][6] || '',
          registrationType: data[i][7] || '',
          note: data[i][8] || '',
          email: data[i][9] ? data[i][9].toString().trim() : '',
          registrationDate: data[i][15] || '',
          studentClass: data[i][10] || '' // العمود L (الفئة)
        };
      }
    }
    throw new Error('لم يتم العثور على الطالب');
  } catch (error) {
    console.error('Error in getStudentData:', error);
    throw error;
  }
}

// دالة جديدة لجلب بيانات الحضور والغياب
function getAttendanceData(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // البحث في جميع الأوراق المحتملة التي قد تحتوي على الانذارات
    var sheetNames = ['الانذارات'];
    var attendanceSheet = null;
    
    for (var i = 0; i < sheetNames.length; i++) {
      attendanceSheet = ss.getSheetByName(sheetNames[i]);
      if (attendanceSheet) break;
    }
    
    if (!attendanceSheet) {
      return {
        success: false,
        message: "لم يتم العثور على ورقة الانذارات"
      };
    }
    
    var data = attendanceSheet.getDataRange().getValues();
    var warningRecords = [];
    
    for (var i = 1; i < data.length; i++) {
      // البحث عن الرقم الجامعي في العمود الأول
      if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
        var record = {
          date: data[i][1] || '',
          type: data[i][2] || 'انذار',
          reason: data[i][3] || '',
          details: data[i][4] || ''
        };
        warningRecords.push(record);
      }
    }
    
    return {
      success: true,
      data: warningRecords,
      message: "تم تحميل بيانات الانذارات بنجاح"
    };
  } catch (error) {
    console.error("Error in getAttendanceData:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب بيانات الانذارات: " + error.message
    };
  }
}
// دالة جديدة لجلب الحالة الدراسية
function getStudentStatus(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return {
        success: false,
        message: "ورقة الحالة الدراسية غير موجودة"
      };
    }
    
    var data = statusSheet.getDataRange().getValues();
    
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        return {
          success: true,
          status: data[i][1] || 'غير محدد',
          year: data[i][2] || 'غير محدد',
          notes: data[i][3] || ''
        };
      }
    }
    
    return {
      success: false,
      message: "لم يتم العثور على الطالب في سجل الحالة الدراسية"
    };
  } catch (error) {
    console.error("Error in getStudentStatus:", error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب الحالة الدراسية"
    };
  }
}
// دالة لإنشاء ورقة إعدادات الفئات الأولى إذا لم تكن موجودة
function createFirstYearSettingsSheet() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    let sheet = ss.getSheetByName('إعدادات_الفئات_الأولى');
    
    if (!sheet) {
      sheet = ss.insertSheet('إعدادات_الفئات_الأولى');
      
      // إنشاء العناوين بنفس تنسيق إعدادات_الفئات
      const headers = ['الفئة', 'السعة القصوى'];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // إضافة البيانات الافتراضية
      const defaultData = [
        ['أ', 100],
        ['ب', 100],
        ['ج', 100],
        ['د', 100]
      ];
      
      sheet.getRange(2, 1, defaultData.length, defaultData[0].length).setValues(defaultData);
      
      // تنسيق الورقة
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers.length);
      
      console.log('تم إنشاء ورقة إعدادات_الفئات_الأولى بنجاح');
    }
    
    return sheet;
  } catch (error) {
    console.error('Error creating first year settings sheet:', error);
    throw error;
  }
}
// ملاحظات: تم إزالة منطق عرض الانذارات والحالة من سكربت الخادم لأن هذا هو كود واجهة (DOM).
// احتفظ بهذه الوظائف داخل ملفات HTML/JS واستخدم استدعاءات `google.script.run` إلى دوال الخادم المناسبة.
function sendPasswordChangeConfirmation(email, studentName) {
  try {
    const subject = "تم تغيير كلمة السر بنجاح - بوابة الطالب";
    const body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #f9f9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #4361ee; margin-bottom: 5px;">بوابة الطالب</h2>
        <p style="color: #666; margin-top: 0;">المعهد التقاني لطب الأسنان</p>
      </div>
      
      <div style="background: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05);">
        <h3 style="color: #333; margin-top: 0;">مرحباً ${studentName},</h3>
        <p>تم تغيير كلمة السر لحسابك في بوابة الطالب بنجاح.</p>
        
        <div style="background: #f5f7ff; padding: 15px; border-radius: 8px; margin: 20px 0; text-align: center;">
          <p style="margin: 0; font-weight: bold; color: #4361ee;">تم تحديث كلمة السر بنجاح</p>
          <p style="margin: 5px 0 0; font-size: 14px; color: #666;">في ${new Date().toLocaleString('ar-EG')}</p>
        </div>
        
        <p>إذا لم تقم بتغيير كلمة السر بنفسك، يرجى مراجعة المعهد بالسرعى القصوى.</p>
        
        <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
          <p style="font-size: 12px; color: #999;">هذه رسالة تلقائية، لا ترد عليها.</p>
          <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} بوابة الطالب - جميع الحقوق محفوظة</p>
        </div>
      </div>
    </div>
    `;
    
    MailApp.sendEmail({
      to: email,
      subject: subject,
      htmlBody: body
    });
    
    return true;
  } catch (error) {
    console.error("Error sending password change confirmation:", error);
    return false;
  }
}
// تم إزالة دوال التحقق من الواجهة (verifyAndReset, checkPasswordStrength) من سكربت الخادم.
// ضع منطق التحقق من الحقول وعناصر DOM داخل ملفات HTML/JS الخاصة بالواجهات، واستدعِ دوال الخادم المناسبة عبر `google.script.run`.

function getStudentEmail(studentId) {
  const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  const mainSheet = ss.getSheetByName('الطلاب');
  const data = mainSheet.getDataRange().getValues();
  
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] == studentId) {
      // التصحيح: تغيير من العمود 5 إلى العمود 9 (العمود J)
      return data[i][9] || ''; // العمود 9 = العمود J في Sheets
    }
  }
  
  return '';
}
function setupLogSheet() {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var logSheet = ss.getSheetByName('السجل');
  
  if (!logSheet) {
    logSheet = ss.insertSheet('السجل');
    var headers = [
      'التاريخ والوقت',
      'نوع الإجراء',
      'الرقم الجامعي',
      'اسم الطالب',
      'التفاصيل',
      'المشرف المسؤول'
    ];
    logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    logSheet.setFrozenRows(1);
  }
  
  return logSheet;
}

function updateStudentData(e) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    
    // استخدام getDisplayValues للحصول على القيم كما تظهر للمستخدم
    const data = mainSheet.getDataRange().getDisplayValues();
    
    let rowIndex = -1;
    let studentName = '';
    let currentEmail = '';
    let storedPassword = '';
    
    // البحث عن الطالب
    for (let i = 0; i < data.length; i++) {
      if (data[i][0].toString().trim() === e.studentId.toString().trim()) {
        rowIndex = i + 1;
        studentName = data[i][2];
        currentEmail = data[i][9] || ''; // البريد الإلكتروني في العمود 9
        storedPassword = data[i][1] || '';
        break;
      }
    }
    
    if (rowIndex === -1) {
      return { 
        success: false, 
        message: "❌ لم يتم العثور على الطالب. يرجى التأكد من الرقم الجامعي" 
      };
    }
    
    // تنظيف المدخلات
    const enteredPassword = (e.currentPassword || '').toString().trim();
    storedPassword = storedPassword.toString().trim();
    
    // تسجيل للمراقبة (يمكن إزالته لاحقاً)
    Logger.log(`[DEBUG] 
      الرقم الجامعي: ${e.studentId}
      كلمة السر المدخلة: '${enteredPassword}'
      كلمة السر المخزنة: '${storedPassword}'
      هل متطابقة؟ ${storedPassword === enteredPassword}
    `);
    
    if (storedPassword !== enteredPassword) {
      return { 
        success: false, 
        message: `❌ كلمة السر غير صحيحة. يرجى:
- التأكد من عدم وجود مسافات قبل أو بعد
- التأكد من حالة الأحرف (كبير/صغير)
- إعادة إدخال كلمة السر بعناية` 
      };
    }
    
    // التحقق من صحة البريد الإلكتروني إذا تم تقديمه
    const newEmail = (e.email || '').toString().trim();
    if (newEmail && !isValidEmail(newEmail)) {
      return { 
        success: false, 
        message: "❌ صيغة البريد الإلكتروني غير صحيحة" 
      };
    }
    
    // التحقق من كلمة السر الجديدة إذا تم تقديمها
    const newPassword = (e.newPassword || '').toString().trim();
    if (newPassword && newPassword.length < 3) {
      return { 
        success: false, 
        message: "❌ كلمة السر الجديدة يجب أن تحتوي على 3 أحرف على الأقل" 
      };
    }
    
    // تحديث البيانات
    if (newPassword) {
      mainSheet.getRange(rowIndex, 2).setValue(newPassword); // العمود B (كلمة السر)
    }
    
    if (newEmail) {
      mainSheet.getRange(rowIndex, 10).setValue(newEmail); // العمود J (البريد الإلكتروني)
    }
    
    // تسجيل التعديل في السجل
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      'تحديث بيانات الطالب',
      e.studentId,
      studentName,
      `تم تحديث ${newEmail ? 'البريد الإلكتروني ' : ''}${newPassword ? 'وكلمة السر' : ''}`,
      'الطالب'
    ];
    logSheet.appendRow(logData);
    
    // إرسال بريد تأكيدي إذا تم تغيير البريد الإلكتروني
    if (newEmail && newEmail !== currentEmail) {
      sendUpdateConfirmationEmail(newEmail, studentName, e.studentId);
    }
    
    return { 
      success: true, 
      message: "✅ تم تحديث البيانات بنجاح" 
    };
    
  } catch (error) {
    console.error('Error updating student data:', error);
    return { 
      success: false, 
      message: "❌ حدث خطأ غير متوقع. يرجى المحاولة لاحقاً" 
    };
  }
}

function isValidEmail(email) {
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email);
}

function sendUpdateConfirmationEmail(email, studentName, studentId) {
  try {
    const subject = "تم تحديث بياناتك في بوابة الطالب";
    const body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #f9f9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #4361ee; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة الطالب الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05);">
        <h3 style="color: #333; margin-top: 0;">مرحباً ${studentName},</h3>
        <p>تم تحديث بياناتك في بوابة الطالب بنجاح.</p>
        
        <div style="background: #f5f7ff; padding: 15px; border-radius: 8px; margin: 20px 0; text-align: center;">
          <p style="margin: 0; font-weight: bold; color: #4361ee;">تفاصيل التحديث</p>
          <p style="margin: 5px 0 0; font-size: 14px; color: #666;">الرقم الجامعي: ${studentId}</p>
          <p style="margin: 5px 0 0; font-size: 14px; color: #666;">البريد الإلكتروني الجديد: ${email}</p>
        </div>
        
        <p>إذا لم تقم بهذا التحديث بنفسك، يرجى مراجعة المعهد بالسرعة القصوى.</p>
        
        <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
          <p style="font-size: 12px; color: #999;">هذه رسالة تلقائية، لا ترد عليها.</p>
          <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} بوابة الطالب - جميع الحقوق محفوظة</p>
        </div>
      </div>
    </div>
    `;
    
    MailApp.sendEmail({
      to: email,
      subject: subject,
      htmlBody: body
    });
    
    return true;
  } catch (error) {
    console.error("Error sending confirmation email:", error);
    return false;
  }
}
function deleteStudent(e) {
  try {
    var studentId = e.parameter.studentId;
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب اسم الطالب للتسجيل في السجل
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var studentName = '';
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId) {
        studentName = mainData[i][2];
        break;
      }
    }
    
    // حذف الطالب من جميع الأوراق
    deleteStudentFromGradeSheets(studentId);
    
    // جلب اسم المستخدم من PropertiesService
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    // تسجيل الحذف في السجل
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'حذف الطالب',
      studentId,
      studentName,
      'تم حذف الطالب من البوابة',
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return showAdminDashboard('تم حذف الطالب بنجاح من جميع السجلات');
  } catch (error) {
    console.error('Error deleting student:', error);
    return showAdminDashboard('حدث خطأ أثناء حذف الطالب: ' + error.message);
  }
}
function deleteStudentFromGradeSheets(studentId) {
var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
var sheets = ['الطلاب', 'أعمال_السنة', 'العملي', 'النظري'];
sheets.forEach(function(sheetName) {
var sheet = ss.getSheetByName(sheetName);
if (sheet) {
var data = sheet.getDataRange().getValues();
// نستخدم حلقة عكسية لتجنب مشاكل الفهرس عند الحذف
for (var i = data.length - 1; i >= 0; i--) {
if (data[i][0] == studentId) {
sheet.deleteRow(i + 1);
break; // نخرج من الحلقة بعد الحذف
}
}
}
});
}
function addNewStudent(e) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    var newStudentData = [
      e.parameter.newStudentId,
      e.parameter.newPassword,
      e.parameter.newName,
      e.parameter.newYearMajor,
      e.parameter.newNote || ''
    ];
    
    mainSheet.appendRow(newStudentData);
    addStudentToGradeSheets(e.parameter.newStudentId);
    
    // جلب اسم المستخدم من PropertiesService
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    // تسجيل الإضافة في السجل
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'إضافة طالب جديد',
      e.parameter.newStudentId,
      e.parameter.newName,
      'تم إضافة طالب جديد إلى البوابة',
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return showAdminDashboard('تم إضافة الطالب الجديد بنجاح');
  } catch (error) {
    console.error('Error adding student:', error);
    return showAdminDashboard('حدث خطأ أثناء إضافة الطالب الجديد');
  }
}
function addStudentToGradeSheets(studentId) {
var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
var sheets = ['أعمال_السنة', 'العملي', 'النظري'];
sheets.forEach(function(sheetName) {
var sheet = ss.getSheetByName(sheetName);
if (sheet) {
var lastRow = sheet.getLastRow();
var numCols = sheet.getLastColumn();
var emptyRow = Array(numCols).fill('');
emptyRow[0] = studentId;
sheet.getRange(lastRow + 1, 1, 1, numCols).setValues([emptyRow]);
}
});
}
function getStudentGrades(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب بيانات المواد أولاً لتحديد عددها
    var subjectsSheet = ss.getSheetByName('المواد');
    var subjectsData = subjectsSheet.getDataRange().getValues();
    var totalSubjects = subjectsData[0].length - 1; // نطرح العمود الأول
    
    // جلب الطالب مع ضمان تطابق عدد المواد
    var coursework = getGradesForSheet(ss, 'أعمال_السنة', studentId, totalSubjects);
    var practical = getGradesForSheet(ss, 'العملي', studentId, totalSubjects);
    var theoretical = getGradesForSheet(ss, 'النظري', studentId, totalSubjects);
    
    return {
      coursework: coursework,
      practical: practical,
      theoretical: theoretical,
      subjectsCount: totalSubjects
    };
  } catch (error) {
    console.error("Error in getStudentGrades:", error);
    return {
      coursework: [],
      practical: [],
      theoretical: [],
      subjectsCount: 0
    };
  }
}

function updateStudentGrades(e) {
  try {
    var studentId = e.parameter.studentId;
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var studentName = '';
    
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId) {
        studentName = mainData[i][2];
        break;
      }
    }
    
    // جلب الطالب القديمة للطالب
    var oldGrades = getStudentGrades(studentId);
    
    // تحديث الطالب الجديدة
    updateGradesInSheet(ss, 'أعمال_السنة', studentId, e.parameter, 'coursework');
    updateGradesInSheet(ss, 'العملي', studentId, e.parameter, 'practical');
    updateGradesInSheet(ss, 'النظري', studentId, e.parameter, 'theoretical');
    
    // جلب الطالب الجديدة للمقارنة
    var newGrades = getStudentGrades(studentId);
    
    // إنشاء نص التفاصيل
    var details = createGradeChangeDetails(oldGrades, newGrades, studentId);
    
    // جلب اسم المستخدم من PropertiesService
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    // تسجيل التعديل في السجل
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'تعديل الطالب',
      studentId,
      studentName,
      details,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return showAdminDashboard('تم تحديث الطالب بنجاح');
  } catch (error) {
    console.error('Error updating grades:', error);
    return showAdminDashboard('حدث خطأ أثناء تحديث الطالب');
  }
}
function createGradeChangeDetails(oldGrades, newGrades, studentId) {
  var changes = [];
  var subjectsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('أعمال_السنة');
  var subjects = subjectsSheet.getRange(1, 2, 1, subjectsSheet.getLastColumn()-1).getValues()[0];
  
  // مقارنة الطالب القديمة بالجديدة
  for (var i = 0; i < subjects.length; i++) {
    var subject = subjects[i];
    var oldCoursework = oldGrades.coursework[i] || 0;
    var newCoursework = newGrades.coursework[i] || 0;
    var oldPractical = oldGrades.practical[i] || 0;
    var newPractical = newGrades.practical[i] || 0;
    var oldTheoretical = oldGrades.theoretical[i] || 0;
    var newTheoretical = newGrades.theoretical[i] || 0;
    
    var subjectChanges = [];
    if (oldCoursework !== newCoursework) {
      subjectChanges.push(`أعمال السنة: ${oldCoursework} → ${newCoursework}`);
    }
    if (oldPractical !== newPractical) {
      subjectChanges.push(`العملي: ${oldPractical} → ${newPractical}`);
    }
    if (oldTheoretical !== newTheoretical) {
      subjectChanges.push(`النظري: ${oldTheoretical} → ${newTheoretical}`);
    }
    
    if (subjectChanges.length > 0) {
      changes.push(`${subject}: ${subjectChanges.join(', ')}`);
    }
  }
  
  return changes.length > 0 ? 
    `تم تعديل الطالب التالية:\n${changes.join('\n')}` : 
    'لم يتم العثور على أي تغييرات';
}
function updateGradesInSheet(ss, sheetName, studentId, params, prefix) {
var sheet = ss.getSheetByName(sheetName);
if (!sheet) return;
var data = sheet.getDataRange().getValues();
var rowIndex = -1;
for (var i = 0; i < data.length; i++) {
if (data[i][0] == studentId) {
rowIndex = i;
break;
}
}
if (rowIndex === -1) return;
var newGrades = [];
var i = 0;
while (params[prefix + '_' + i] !== undefined) {
newGrades.push(params[prefix + '_' + i] || '');
i++;
}
if (newGrades.length > 0) {
sheet.getRange(rowIndex + 1, 2, 1, newGrades.length).setValues([newGrades]);
}
}
function exportStudentsData() {
var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
var url = ss.getUrl().replace(/edit$/, 'export?format=xlsx');
return url;
}
// ملاحظة: دوال `getUrl()` و`getLastUpdated()` معرفة مسبقاً في الملف؛ تم تجنب التكرار هنا.
function updateLastModified() {
var scriptProperties = PropertiesService.getScriptProperties();
scriptProperties.setProperty('lastUpdated', new Date().toISOString());
return getLastUpdated();
}
function doPost(e) {
  try {
    // تحديث وقت التعديل الأخير
    updateLastModified();
    
    // معالجة طلبات بوابة الحضور أولاً
    if (e.parameter.action === 'saveAttendanceAndRegisterAbsence') {
      return handleSaveAttendanceAndRegisterAbsence(e);
    }
    
    if (e.parameter.action === 'getStudentsByClass') {
      return handleGetStudentsByClass(e);
    }
    
    if (e.parameter.action === 'getStudentData') {
      return handleGetStudentData(e);
    }
    
    if (e.parameter.action === 'getCoursesList') {
      return handleGetCoursesList();
    }
    
    if (e.parameter.action === 'getWarningsSheetId') {
      return handleGetWarningsSheetId();
    }
    
    if (e.parameter.action === 'getAvailableClasses') {
      var studentId = e.parameter.studentId;
      var classes = getAvailableClasses(studentId);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        classes: classes
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (e.parameter.action === 'debugClassSystem') {
      var studentId = e.parameter.studentId;
      var result = debugStudentClassSystem(studentId);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e.parameter.action === 'debugStatusStructure') {
      var result = debugStatusSheetStructure();
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (e.parameter.action === 'getStudentYear') {
      var studentId = e.parameter.studentId;
      var year = getStudentYear(studentId);
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        studentId: studentId,
        year: year
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // معالجة طلبات المشرفين
    if (e.parameter.action === 'adminLogin') {
      return handleAdminLogin(e);
    }
    
    if (e.parameter.action === 'updateStudent') {
      return handleUpdateStudent(e);
    }
    
    if (e.parameter.action === 'deleteStudent') {
      return handleDeleteStudent(e);
    }
    
    if (e.parameter.action === 'addStudent') {
      return handleAddStudent(e);
    }
    
    if (e.parameter.action === 'updateGrades') {
      return handleUpdateGrades(e);
    }
    
    if (e.parameter.action === 'addWarning') {
      return handleAddWarning(e);
    }
    
    if (e.parameter.action === 'updateStatus') {
      return handleUpdateStatus(e);
    }
    
    if (e.parameter.action === 'backup') {
      return handleBackupRequest(e);
    }

    if (e.parameter.action === 'getFirstYearSchedule') {
      var result = getFirstYearSchedule();
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (e.parameter.action === 'getFirstYearStudents') {
      var result = getFirstYearStudents();
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (e.parameter.action === 'resetPassword') {
      return handleResetPassword(e);
    }
    
    if (e.parameter.action === 'changeClass') {
      return handleChangeClass(e);
    }
    
    if (e.parameter.action === 'getSchedule') {
      return handleGetSchedule(e);
    }

    // إذا لم يكن أي من الطلبات أعلاه، نفترض أنه طلب تسجيل دخول طالب
    var studentId = e.parameter.rl;
    var password = e.parameter.pw;
    
    if (!studentId || !password) {
      return showMessage('الرجاء إدخال الرقم الجامعي وكلمة السر');
    }
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    
    var studentFound = false;
    var studentName = '';
    var studentFatherName = '';
    var studentLastName = '';
    var studentDepartment = '';
    var studentPhone = '';
    var studentRegistrationType = '';
    var studentNote = '';
    var studentEmail = '';
    var studentRegistrationDate = '';
    var studentClass = '';
    var studentLastClassChange = '';
    
    // البحث عن الطالب
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId && mainData[i][1] == password) {
        studentFound = true;
        studentName = mainData[i][2] || '';
        studentFatherName = mainData[i][3] || '';
        studentLastName = mainData[i][4] || '';
        studentDepartment = mainData[i][5] || '';
        studentPhone = mainData[i][6] || '';
        studentRegistrationType = mainData[i][7] || '';
        studentNote = mainData[i][8] || '';
        studentEmail = mainData[i][9] ? mainData[i][9].toString().trim() : '';
        studentRegistrationDate = mainData[i][15] || '';
        studentClass = mainData[i][10] || '';
        studentLastClassChange = mainData[i][11] || '';
        
        // إنشاء الاسم الثلاثي
        var fullName = studentName;
        if (studentFatherName) fullName += ' ' + studentFatherName;
        if (studentLastName) fullName += ' ' + studentLastName;
        
        break;
      }
    }
    
    if (!studentFound) {
      return showMessage('البيانات المدخلة غير صحيحة');
    }
    
    // تحديد الصفحة المطلوبة
    var page = e.parameter.page || 'results';
    
    // إنشاء كائن بيانات الطالب المشتركة
    var studentData = {
      id: studentId,
      name: studentName,
      fatherName: studentFatherName,
      lastName: studentLastName,
      fullName: fullName,
      department: studentDepartment,
      phone: studentPhone,
      registrationType: studentRegistrationType,
      note: studentNote,
      email: studentEmail,
      registrationDate: studentRegistrationDate,
      studentClass: studentClass,
      lastClassChange: studentLastClassChange,
      password: password,
      lastUpdated: getLastUpdated()
    };
    
    // توجيه حسب الصفحة المطلوبة
    switch(page) {
      case 'attendance':
        var attendanceData = getAttendanceData(studentId);
        if (!attendanceData.success) {
          return showMessage(attendanceData.message);
        }
        studentData.attendanceRecords = attendanceData.data;
        studentData.subjects = attendanceData.subjects;
        return renderPage('attendance', studentData);
        
      case 'status':
        var statusData = getStudentStatus(studentId);
        if (!statusData.success) {
          return showMessage(statusData.message);
        }
        studentData.status = statusData.status;
        studentData.studyYear = statusData.year;
        studentData.statusNotes = statusData.notes;
        return renderPage('status', studentData);
        
      case 'schedule':
        var scheduleData = getWeeklySchedule(studentId);
        if (!scheduleData.success) {
          return showMessage(scheduleData.message);
        }
        studentData.schedule = scheduleData.schedule;
        return renderPage('schedule', studentData);
        
      default: // results
        var gradesData = getGradesData(ss, studentId);
        Object.assign(studentData, gradesData);
        return renderPage('result', studentData);
    }
    
  } catch (error) {
    console.error('Error in doPost:', error);
    return showMessage('حدث خطأ في البوابة: ' + error.message);
  }
}

// ============================================================================
// معالجات بوابة الحضور والغياب
// ============================================================================

function handleSaveAttendanceAndRegisterAbsence(e) {
  try {
    var attendanceData = JSON.parse(e.parameter.attendanceData || '[]');
    var course = e.parameter.course;
    var classGroup = e.parameter.classGroup;
    
    console.log('بدء حفظ الحضور وتسجيل الغياب:', {
      attendanceDataCount: attendanceData.length,
      course: course,
      classGroup: classGroup
    });
    
    var result = saveAttendanceAndRegisterAbsence(attendanceData, course, classGroup);
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in handleSaveAttendanceAndRegisterAbsence:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleGetStudentsByClass(e) {
  try {
    var classGroup = e.parameter.classGroup;
    var students = getStudentsByClass(classGroup);
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      students: students
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    console.error('Error in handleGetStudentsByClass:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleGetStudentData(e) {
  try {
    var studentId = e.parameter.studentId;
    var expectedClass = e.parameter.expectedClass;
    
    var result = getStudentData(studentId, expectedClass);
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in handleGetStudentData:', error);
    return ContentService.createTextOutput(JSON.stringify({
      error: true,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleGetCoursesList() {
  try {
    var courses = getCoursesList();
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      courses: courses
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    console.error('Error in handleGetCoursesList:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleGetWarningsSheetId() {
  try {
    var result = getWarningsSheetId();
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in handleGetWarningsSheetId:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// دالة مساعدة لجلب بيانات الطالب
function getGradesData(ss, studentId) {
  try {
    // جلب أسماء المواد من ورقة المواد حسب الفصول
    var subjectsSheet = ss.getSheetByName('المواد');
    if (!subjectsSheet) {
      throw new Error("ورقة المواد غير موجودة!");
    }
    
    // جلب جميع بيانات المواد
    var subjectsData = subjectsSheet.getDataRange().getValues();
    
    // استخراج المواد لكل فصل مع تصفية القيم الفارغة
    var year1Semester1Subjects = subjectsData[0].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year1Semester2Subjects = subjectsData[1].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year2Semester1Subjects = subjectsData[2].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year2Semester2Subjects = subjectsData[3].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    
    // جلب الطالب من جميع الأوراق
    var coursework = getGradesForSheet(ss, 'أعمال_السنة', studentId);
    var practical = getGradesForSheet(ss, 'العملي', studentId);
    var theoretical = getGradesForSheet(ss, 'النظري', studentId);
    var examHelp = getGradesForSheet(ss, 'مساعدة', studentId); // جلب علامات المساعدة الامتحانية
    
    // دالة مساعدة لإنشاء بيانات المواد والطالب
    function prepareGrades(subjects, startIndex) {
        var grades = [];
        for (var i = 0; i < subjects.length; i++) {
            var idx = startIndex + i;
            var cw = idx < coursework.length ? coursework[idx] : '';
            var pr = idx < practical.length ? practical[idx] : '';
            var th = idx < theoretical.length ? theoretical[idx] : '';
            var eh = idx < examHelp.length ? examHelp[idx] : ''; // علامات المساعدة الامتحانية
            
            // تحويل القيم إلى أرقام للتحقق
            var cwNum = cw ? parseFloat(cw) : 0;
            var prNum = pr ? parseFloat(pr) : 0;
            var thNum = th ? parseFloat(th) : 0;
            var ehNum = eh ? parseFloat(eh) : 0; // تحويل علامات المساعدة إلى رقم
            
            // التحقق إذا كانت المادة تحتوي على أي علامة
            var hasAnyGrade = cwNum > 0 || prNum > 0 || thNum > 0 || ehNum > 0;
            
            // إذا كانت المادة ليس لها أي علامات، تخطها
            if (!hasAnyGrade) continue;
            
            var total = cwNum + prNum + thNum;
            
            grades.push({
                subject: subjects[i],
                coursework: cw,
                practical: pr,
                theoretical: th,
                examHelp: eh, // إضافة علامات المساعدة الامتحانية
                total: total > 0 ? total.toString() : '',
                isCourseworkFailed: cwNum < 12,
                isPracticalFailed: prNum < 9,
                isTheoreticalFailed: thNum < 9,
                isTotalFailed: total < 60,
                hasAnyGrade: hasAnyGrade
            });
        }
        return grades;
    }
    
    // تحضير بيانات الطالب لكل فصل (سيتم تصفيتها تلقائياً)
    var year1Semester1Grades = prepareGrades(year1Semester1Subjects, 0);
    var year1Semester2Grades = prepareGrades(year1Semester2Subjects, year1Semester1Subjects.length);
    var year2Semester1Grades = prepareGrades(year2Semester1Subjects, year1Semester1Subjects.length + year1Semester2Subjects.length);
    var year2Semester2Grades = prepareGrades(year2Semester2Subjects, year1Semester1Subjects.length + year1Semester2Subjects.length + year2Semester1Subjects.length);
    
    function calculateAverage(grades) {
        var sum = 0;
        var count = 0;
        grades.forEach(function(grade) {
            if (grade.total && !isNaN(grade.total)) {
                sum += parseFloat(grade.total);
                count++;
            }
        });
        return count > 0 ? (sum / count) : 0;
    }
    
    var semester1Avg = calculateAverage(year1Semester1Grades);
    var semester2Avg = calculateAverage(year1Semester2Grades);
    var semester3Avg = calculateAverage(year2Semester1Grades);
    var semester4Avg = calculateAverage(year2Semester2Grades);
    
    // حساب المعدل التراكمي
    var totalSum = semester1Avg + semester2Avg + semester3Avg + semester4Avg;
    var semesterCount = [semester1Avg, semester2Avg, semester3Avg, semester4Avg].filter(avg => avg > 0).length;
    var finalAverage = semesterCount > 0 ? (totalSum / semesterCount) : 0;
    
    return {
        year1Semester1: {
            name: "السنة الأولى - الفصل الأول",
            subjects: year1Semester1Grades,
            average: semester1Avg.toFixed(2),
            percentage: (semester1Avg / 100 * 100).toFixed(2)
        },
        year1Semester2: {
            name: "السنة الأولى - الفصل الثاني",
            subjects: year1Semester2Grades,
            average: semester2Avg.toFixed(2),
            percentage: (semester2Avg / 100 * 100).toFixed(2)
        },
        year2Semester1: {
            name: "السنة الثانية - الفصل الأول",
            subjects: year2Semester1Grades,
            average: semester3Avg.toFixed(2),
            percentage: (semester3Avg / 100 * 100).toFixed(2)
        },
        year2Semester2: {
            name: "السنة الثانية - الفصل الثاني",
            subjects: year2Semester2Grades,
            average: semester4Avg.toFixed(2),
            percentage: (semester4Avg / 100 * 100).toFixed(2)
        },
        finalAverage: finalAverage.toFixed(2),
        finalPercentage: (finalAverage / 100 * 100).toFixed(2)
    };
  } catch (error) {
    console.error("Error in getGradesData:", error);
    return {
        year1Semester1: { name: "السنة الأولى - الفصل الأول", subjects: [], average: "0.00", percentage: "0.00" },
        year1Semester2: { name: "السنة الأولى - الفصل الثاني", subjects: [], average: "0.00", percentage: "0.00" },
        year2Semester1: { name: "السنة الثانية - الفصل الأول", subjects: [], average: "0.00", percentage: "0.00" },
        year2Semester2: { name: "السنة الثانية - الفصل الثاني", subjects: [], average: "0.00", percentage: "0.00" },
        finalAverage: "0.00",
        finalPercentage: "0.00"
    };
  }
}
// دالة مساعدة لعرض الصفحات
function renderPage(templateName, data) {
  var template = HtmlService.createTemplateFromFile(templateName);
  template.data = data;
  return template.evaluate()
    .setTitle(data.name || 'بوابة الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// دالة لإنشاء روابط الصفحات
function getPageUrl(studentId, password, page) {
  console.log('Generating URL for:', studentId, page);
  var url = ScriptApp.getService().getUrl();
  var fullUrl = url + "?rl=" + encodeURIComponent(studentId) + 
         "&pw=" + encodeURIComponent(password) + 
         "&page=" + encodeURIComponent(page);
  console.log('Generated URL:', fullUrl);
  return fullUrl;
}
function showResultsPage(studentId, studentName, studentYearMajor, studentNote, studentEmail, password) {
    // الكود الحالي لصفحة النتائج
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب أسماء المواد من ورقة المواد حسب الفصول
    var subjectsSheet = ss.getSheetByName('المواد');
    if (!subjectsSheet) {
        console.error("ورقة المواد غير موجودة!");
        return showMessage('ورقة المواد غير موجودة في البوابة');
    }
    
    // جلب جميع بيانات المواد
    var subjectsData = subjectsSheet.getDataRange().getValues();
    
    // استخراج المواد لكل فصل مع تصفية القيم الفارغة
    var year1Semester1Subjects = subjectsData[0].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year1Semester2Subjects = subjectsData[1].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year2Semester1Subjects = subjectsData[2].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    var year2Semester2Subjects = subjectsData[3].slice(1).filter(function(item) {
        return item && item.toString().trim() !== '';
    });
    
    // جلب الطالب من جميع الأوراق
    var coursework = getGradesForSheet(ss, 'أعمال_السنة', studentId);
    var practical = getGradesForSheet(ss, 'العملي', studentId);
    var theoretical = getGradesForSheet(ss, 'النظري', studentId);
    
    // دالة مساعدة لإنشاء بيانات المواد والطالب
    function prepareGrades(subjects, startIndex) {
        var grades = [];
        for (var i = 0; i < subjects.length; i++) {
            var idx = startIndex + i;
            var cw = idx < coursework.length ? coursework[idx] : '';
            var pr = idx < practical.length ? practical[idx] : '';
            var th = idx < theoretical.length ? theoretical[idx] : '';
            
            // تحويل القيم إلى أرقام للتحقق
            var cwNum = cw ? parseFloat(cw) : 0;
            var prNum = pr ? parseFloat(pr) : 0;
            var thNum = th ? parseFloat(th) : 0;
            var total = cwNum + prNum + thNum;
            
            grades.push({
                subject: subjects[i],
                coursework: cw,
                practical: pr,
                theoretical: th,
                total: total > 0 ? total.toString() : '',
                isCourseworkFailed: cwNum < 12,
                isPracticalFailed: prNum < 9,
                isTheoreticalFailed: thNum < 9,
                isTotalFailed: total < 60
            });
        }
        return grades;
    }
    
    // تحضير بيانات الطالب لكل فصل
    var year1Semester1Grades = prepareGrades(year1Semester1Subjects, 0);
    var year1Semester2Grades = prepareGrades(year1Semester2Subjects, year1Semester1Subjects.length);
    var year2Semester1Grades = prepareGrades(year2Semester1Subjects, year1Semester1Subjects.length + year1Semester2Subjects.length);
    var year2Semester2Grades = prepareGrades(year2Semester2Subjects, year1Semester1Subjects.length + year1Semester2Subjects.length + year2Semester1Subjects.length);
    
    // حساب المعدل لكل فصل
    function calculateSemesterAverage(grades) {
        var sum = 0;
        var count = 0;
        grades.forEach(function(grade) {
            if (grade.total && !isNaN(grade.total)) {
                sum += parseFloat(grade.total);
                count++;
            }
        });
        return count > 0 ? (sum / count) : 0;
    }
    
    var semester1Avg = calculateSemesterAverage(year1Semester1Grades);
    var semester2Avg = calculateSemesterAverage(year1Semester2Grades);
    var semester3Avg = calculateSemesterAverage(year2Semester1Grades);
    var semester4Avg = calculateSemesterAverage(year2Semester2Grades);
    
    // حساب المعدل التراكمي
    var totalSum = semester1Avg + semester2Avg + semester3Avg + semester4Avg;
    var semesterCount = [semester1Avg, semester2Avg, semester3Avg, semester4Avg].filter(avg => avg > 0).length;
    var finalAverage = semesterCount > 0 ? (totalSum / semesterCount) : 0;
    
    // إنشاء القالب مع الأزرار
    var template = HtmlService.createTemplateFromFile('result');
    template.data = {
        name: studentName,
        id: studentId,
        year: studentYearMajor,
        note: studentNote,
        email: studentEmail,
        password: password, // إضافة كلمة السر للقالب
        year1Semester1: {
            name: "السنة الأولى - الفصل الأول",
            subjects: year1Semester1Grades,
            average: semester1Avg.toFixed(2),
            percentage: (semester1Avg / 100 * 100).toFixed(2)
        },
        year1Semester2: {
            name: "السنة الأولى - الفصل الثاني",
            subjects: year1Semester2Grades,
            average: semester2Avg.toFixed(2),
            percentage: (semester2Avg / 100 * 100).toFixed(2)
        },
        year2Semester1: {
            name: "السنة الثانية - الفصل الأول",
            subjects: year2Semester1Grades,
            average: semester3Avg.toFixed(2),
            percentage: (semester3Avg / 100 * 100).toFixed(2)
        },
        year2Semester2: {
            name: "السنة الثانية - الفصل الثاني",
            subjects: year2Semester2Grades,
            average: semester4Avg.toFixed(2),
            percentage: (semester4Avg / 100 * 100).toFixed(2)
        },
        finalAverage: finalAverage.toFixed(2),
        finalPercentage: (finalAverage / 100 * 100).toFixed(2),
        lastUpdated: getLastUpdated()
    };
    
    return template.evaluate()
        .setTitle('كشف الطالب')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function showAttendancePage(studentId, studentName, studentYearMajor, studentNote, studentEmail, password) {
  var attendanceData = getAttendanceData(studentId);
  
  if (!attendanceData.success) {
    return showMessage(attendanceData.message);
  }
  
  var template = HtmlService.createTemplateFromFile('attendance');
  template.data = {
    name: studentName,
    id: studentId,
    year: studentYearMajor,
    note: studentNote,
    email: studentEmail,
    password: password,
    attendanceRecords: attendanceData.data,
    subjects: attendanceData.subjects,
    lastUpdated: getLastUpdated()
  };
  
  return template.evaluate()
    .setTitle('سجل الدوام - ' + studentName)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// دالة جديدة لعرض صفحة الحالة الدراسية
function showStatusPage(studentId, studentName, studentYearMajor, studentNote, studentEmail, password) {
  var statusData = getStudentStatus(studentId);
  
  if (!statusData.success) {
    return showMessage(statusData.message);
  }
  
  var template = HtmlService.createTemplateFromFile('status');
  template.data = {
    name: studentName,
    id: studentId,
    year: studentYearMajor,
    note: studentNote,
    email: studentEmail,
    password: password,
    status: statusData.status,
    studyYear: statusData.year,
    statusNotes: statusData.notes,
    lastUpdated: getLastUpdated()
  };
  
  return template.evaluate()
    .setTitle('الحالة الدراسية - ' + studentName)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
// دالة مساعدة لجلب الطالب
function getGradesForSheet(ss, sheetName, studentId) {
  try {
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      console.error("الورقة غير موجودة:", sheetName);
      return [];
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // إرجاع جميع القيم بعد العمود الأول (الرقم الجامعي)
        var grades = data[i].slice(1);
        
        // تحويل القيم الفارغة إلى '--'
        return grades.map(function(item) {
          return item === '' ? '--' : item;
        });
      }
    }
    
    console.error("لم يتم العثور على الطالب في الورقة:", sheetName, "الرقم الجامعي:", studentId);
    return [];
  } catch (error) {
    console.error("Error in getGradesForSheet:", error);
    return [];
  }
}
function debugStudentData(studentId) {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  
  // جلب بيانات الطالب
  var mainSheet = ss.getSheetByName('الطلاب');
  var mainData = mainSheet.getDataRange().getValues();
  var studentData = mainData.find(row => row[0] == studentId);
  
  if (!studentData) {
    return "الطالب غير موجود";
  }
  
  // جلب المواد
  var subjectsSheet = ss.getSheetByName('المواد');
  var subjectsData = subjectsSheet.getDataRange().getValues();
  
  // جلب الطالب
  var coursework = getGradesForSheet(ss, 'أعمال_السنة', studentId);
  var practical = getGradesForSheet(ss, 'العملي', studentId);
  var theoretical = getGradesForSheet(ss, 'النظري', studentId);
  
  return {
    studentInfo: {
      name: studentData[2],
      yearMajor: studentData[3]
    },
    subjectsData: subjectsData,
    coursework: coursework,
    practical: practical,
    theoretical: theoretical
  };
}
function debugStudentLookup(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    var data = mainSheet.getDataRange().getValues();
    
    var studentInfo = null;
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        studentInfo = {
          id: data[i][0],
          name: data[i][2],
          yearMajor: data[i][3],
          email: data[i][5] || ''
        };
        break;
      }
    }
    
    if (studentInfo) {
      return {
        success: true,
        studentInfo: studentInfo,
        message: "تم العثور على الطالب"
      };
    } else {
      return {
        success: false,
        message: "لم يتم العثور على الطالب بالرقم: " + studentId
      };
    }
  } catch (error) {
    return {
      success: false,
      message: "حدث خطأ: " + error.message
    };
  }
}
function handleAddWarning(e) {
  try {
    var result = addWarning(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleAddWarning:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleUpdateStatus(e) {
  try {
    var result = updateStatus(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleUpdateStatus:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleUpdateStudent(e) {
  try {
    var result = updateStudentData(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleUpdateStudent:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleDeleteStudent(e) {
  try {
    var result = deleteStudent(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleDeleteStudent:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleAddStudent(e) {
  try {
    var result = addNewStudent(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleAddStudent:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleUpdateGrades(e) {
  try {
    var result = updateStudentGrades(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('Error in handleUpdateGrades:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function showMessage(msg) {
var template = HtmlService.createTemplateFromFile('index');
template.message = msg;
template.lastUpdated = getLastUpdated();
return template.evaluate()
.setTitle('بوابة الطالب')
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function calculateSemesterAverage(grades) {
  // حساب المعدل فقط للمواد التي لها علامات
  var validGrades = grades.filter(g => g.total && !isNaN(g.total) && g.hasAnyGrade);
  if (validGrades.length === 0) return 0;
  return validGrades.reduce((sum, g) => sum + parseFloat(g.total), 0) / validGrades.length;
}
function prepareGrades(subjects, startIndex) {
  return subjects.map((subject, i) => {
    var idx = startIndex + i;
    var cw = coursework[idx] || '';
    var pr = practical[idx] || '';
    var th = theoretical[idx] || '';
    
    var cwNum = cw ? parseFloat(cw) : 0;
    var prNum = pr ? parseFloat(pr) : 0;
    var thNum = th ? parseFloat(th) : 0;
    var total = cwNum + prNum + thNum;
    
    // التحقق إذا كانت المادة تحتوي على أي علامة
    var hasAnyGrade = cwNum > 0 || prNum > 0 || thNum > 0;
    
    return {
      subject: subject,
      coursework: cw,
      practical: pr,
      theoretical: th,
      total: total > 0 ? total.toString() : '',
      isCourseworkFailed: cwNum < 12,
      isPracticalFailed: prNum < 9,
      isTheoreticalFailed: thNum < 9,
      isTotalFailed: total < 60,
      hasAnyGrade: hasAnyGrade  // إضافة خاصية للتحقق من وجود أي علامة
    };
  }).filter(grade => grade.hasAnyGrade);  // تصفية فقط المواد التي لها علامات
}
function processForm(e) {
  try {
    var action = e.action;
    
    if (action === 'addWarning') {
      return addWarning(e);
    } else if (action === 'updateStatus') {
      return updateStatus(e);
    } else if (action === 'updateStudent') {
      return updateStudentData(e);
    } else if (action === 'addStudent') {
      return addNewStudent(e);
    } else if (action === 'updateGrades') {
      return updateStudentGrades(e);
    }
    
    return { success: false, message: "الإجراء غير معروف" };
  } catch (error) {
    console.error('Error in processForm:', error);
    return { success: false, message: "حدث خطأ: " + error.message };
  }
}

// تسجيل الخروج
// دالة لتسجيل خروج المستخدم
function logoutUser() {
  var scriptProperties = PropertiesService.getScriptProperties();
  scriptProperties.deleteProperty('current_user');
  return true;
}

// دالة للتحقق من مستوى الصلاحية
function getAdminLevel(username) {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var adminSheet = ss.getSheetByName('المشرفين');
  
  if (!adminSheet) {
    return 1; // مستوى افتراضي إذا لم توجد ورقة المشرفين
  }
  
  var adminData = adminSheet.getDataRange().getValues();
  for (var i = 0; i < adminData.length; i++) {
    if (adminData[i][0] === username) {
      return adminData[i][2] || 1; // العمود الثالث يحتوي على مستوى الصلاحية
    }
  }
  
  return 1; // مستوى افتراضي إذا لم يتم العثور على المستخدم
}
function getUserData() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var currentUser = scriptProperties.getProperty('current_user');
  
  if (!currentUser) {
    return {
      name: "مشرف غير معروف",
      role: "مشرف بوابة",
      level: 2
    };
  }
  
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var adminSheet = ss.getSheetByName('المشرفين');
  
  var userData = {
    name: currentUser,
    role: "مشرف درجة ثانية",
    level: 2
  };
  
  if (adminSheet) {
    var adminData = adminSheet.getDataRange().getValues();
    for (var i = 0; i < adminData.length; i++) {
      if (adminData[i][0] === currentUser) {
        userData.role = adminData[i][2] === 1 ? "مشرف درجة أولى" : "مشرف درجة ثانية";
        userData.level = adminData[i][2] === 1 ? 1 : 2;
        break;
      }
    }
  }
  
  return userData;
}
// إضافة تخزين مؤقت للبيانات
var cache = CacheService.getScriptCache();

function getStudentDataWithCache(studentId) {
  var cacheKey = 'student_' + studentId;
  var cachedData = cache.get(cacheKey);
  
  if (cachedData) {
    return JSON.parse(cachedData);
  }
  
  // جلب البيانات من Sheets
  var data = getStudentData(studentId);
  
  // تخزين في الكاش لمدة 5 دقائق
  cache.put(cacheKey, JSON.stringify(data), 300);
  
  return data;
}
// دمج الطلبات بدلاً من طلبات منفصلة
function getStudentDashboardData(studentId) {
  return {
    basicInfo: getStudentData(studentId),
    grades: getStudentGrades(studentId),
    warnings: getAttendanceData(studentId),
    status: getStudentStatus(studentId)
  };
}
// للإنذارات والبيانات التاريخية
function getWarningsPaginated(studentId, page, pageSize) {
  var allWarnings = getAttendanceData(studentId);
  var start = (page - 1) * pageSize;
  var end = start + pageSize;
  
  return {
    data: allWarnings.slice(start, end),
    total: allWarnings.length,
    page: page,
    pageSize: pageSize
  };
}
// القراءة الدفعية بدلاً من القراءة الفردية
function getMultipleStudentsData(studentIds) {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var mainSheet = ss.getSheetByName('الطلاب');
  var data = mainSheet.getDataRange().getValues();
  
  var result = {};
  var studentIdMap = {};
  
  // إنشاء خريطة للطلاب
  for (var i = 0; i < data.length; i++) {
    if (data[i][0]) {
      studentIdMap[data[i][0]] = i;
    }
  }
  
  // جلب البيانات للطلاب المطلوبين فقط
  studentIds.forEach(function(studentId) {
    if (studentIdMap.hasOwnProperty(studentId)) {
      var rowIndex = studentIdMap[studentId];
      result[studentId] = {
        // ... استخراج البيانات من الصف
      };
    }
  });
  
  return result;
}

// دالة محسنة لحفظ الحضور مع تسجيل الغياب التلقائي
function saveAttendanceData(attendanceData, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // 1. حفظ بيانات الحضور في ورقة الحضور
    var attendanceSheet = ss.getSheetByName('الحضور');
    
    // إنشاء ورقة الحضور إذا لم تكن موجودة
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
      attendanceSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    
    // إضافة بيانات الحضور
    var newData = [];
    var presentStudentIds = []; // لتخزين أرقام الطلاب الحاضرين
    
    attendanceData.forEach(function(record) {
      newData.push([
        record.date,
        record.time,
        record.id,
        record.name,
        record.course,
        record.class
      ]);
      presentStudentIds.push(record.id.toString());
    });
    
    if (newData.length > 0) {
      attendanceSheet.getRange(attendanceSheet.getLastRow() + 1, 1, newData.length, newData[0].length)
        .setValues(newData);
    }
    
    // 2. تحديد وتسجيل الطلاب الغائبين
    var absenceResult = registerAbsenceForClass(classGroup, course, presentStudentIds);
    
    // 3. إنشاء ملف Excel منفصل
    var excelFileUrl = createExcelFile(attendanceData, course, classGroup);
    
    return {
      success: true,
      message: "تم حفظ البيانات بنجاح",
      excelUrl: excelFileUrl,
      recordsCount: newData.length,
      course: course,
      class: classGroup,
      absenceReport: absenceResult
    };
    
  } catch (error) {
    console.error('Error in saveAttendanceData:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء حفظ البيانات: " + error.message
    };
  }
}

// دالة لتسجيل الغياب التلقائي للفئة
function registerAbsenceForClass(classGroup, course, presentStudentIds) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب جميع الطلاب في الفئة
    var mainSheet = ss.getSheetByName('الطلاب');
    var data = mainSheet.getDataRange().getValues();
    
    var allStudentsInClass = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][10] === classGroup) {
        var fullName = data[i][2] + 
                      (data[i][3] ? ' ' + data[i][3] : '') + 
                      (data[i][4] ? ' ' + data[i][4] : '');
        
        allStudentsInClass.push({
          id: data[i][0].toString(),
          name: fullName || 'غير معروف'
        });
      }
    }
    
    // تحديد الطلاب الغائبين (الذين ليسوا في قائمة الحاضرين)
    var absentStudents = allStudentsInClass.filter(function(student) {
      return !presentStudentIds.includes(student.id);
    });
    
    // تسجيل إنذارات الغياب إذا وجد غياب
    if (absentStudents.length > 0) {
      var warningsSheet = ss.getSheetByName('الانذارات');
      
      // إنشاء ورقة الإنذارات إذا لم تكن موجودة
      if (!warningsSheet) {
        warningsSheet = ss.insertSheet('الانذارات');
        var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ', 'المادة', 'الفئة'];
        warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      }
      
      var currentDate = new Date().toLocaleDateString('ar-EG');
      var newWarnings = [];
      
      absentStudents.forEach(function(student) {
        var warning = [
          student.id,
          student.name,
          'انذار غياب',
          'غياب غير مبرر',
          `غياب عن محاضرة مادة ${course}`,
          currentDate,
          course,
          classGroup
        ];
        newWarnings.push(warning);
      });
      
      // إضافة الإنذارات إلى الورقة
      if (newWarnings.length > 0) {
        warningsSheet.getRange(warningsSheet.getLastRow() + 1, 1, newWarnings.length, newWarnings[0].length)
          .setValues(newWarnings);
      }
      
      // تسجيل في السجل
      var logSheet = setupLogSheet();
      var logData = [
        new Date(),
        'تسجيل غياب تلقائي',
        '',
        '',
        `تم تسجيل ${absentStudents.length} إنذار غياب للفئة ${classGroup} في مادة ${course}`,
        'بوابة الحضور'
      ];
      logSheet.appendRow(logData);
      
      return {
        absentCount: absentStudents.length,
        message: `تم تسجيل ${absentStudents.length} إنذار غياب تلقائي`,
        absentStudents: absentStudents
      };
    }
    
    return {
      absentCount: 0,
      message: "لا يوجد غياب",
      absentStudents: []
    };
    
  } catch (error) {
    console.error('Error in registerAbsenceForClass:', error);
    return {
      absentCount: 0,
      message: "خطأ في تسجيل الغياب: " + error.message,
      absentStudents: []
    };
  }
}

// دالة لعرض تقرير الغياب
function viewAbsenceReport() {
  if (!window.lastAbsenceReport) return;
  
  const report = window.lastAbsenceReport;
  let reportContent = `
    <h3 style="color: #d32f2f; text-align: center; margin-bottom: 15px;">تقرير الغياب</h3>
    <div style="background: #ffebee; padding: 15px; border-radius: 8px;">
      <strong>إجمالي الغياب:</strong> ${report.absentCount} طالب<br>
      <strong>الحالة:</strong> ${report.message}
    </div>
  `;
  
  if (report.absentCount > 0) {
    reportContent += `
      <div style="margin-top: 15px; max-height: 300px; overflow-y: auto;">
        <h4 style="color: #d32f2f;">قائمة الطلاب الغائبين:</h4>
        <div style="background: white; padding: 10px; border-radius: 5px;">
          ${report.absentStudents.map((student, index) => `
            <div style="padding: 8px; border-bottom: 1px solid #eee; display: flex; justify-content: space-between;">
              <span>${index + 1}. ${student.name}</span>
              <span style="color: #666;">${student.id}</span>
            </div>
          `).join('')}
        </div>
      </div>
    `;
  }
  
  // عرض التقرير في نافذة منبثقة
  const popup = window.open('', 'تقرير الغياب', 'width=600,height=500');
  popup.document.write(`
    <html dir="rtl">
      <head>
        <title>تقرير الغياب</title>
        <style>
          body { font-family: 'Tajawal', sans-serif; padding: 20px; background: #f5f5f5; }
          .container { background: white; padding: 20px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        </style>
      </head>
      <body>
        <div class="container">${reportContent}</div>
      </body>
    </html>
  `);
}
// دالة لتوليد تقرير الحضور
function generateAttendanceReport(date) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const attendanceSheet = ss.getSheetByName('الحضور');
    
    if (!attendanceSheet) {
      return "<p>لا توجد بيانات عن الحضور حتى الآن</p>";
    }
    
    const data = attendanceSheet.getDataRange().getValues();
    const header = data[0];
    const dateIndex = header.indexOf('التاريخ');
    
    if (dateIndex === -1) {
      return "<p>تنسيق البيانات غير صحيح</p>";
    }
    
    // تصفية البيانات حسب التاريخ
    const filteredData = data.filter((row, index) => {
      return index > 0 && row[dateIndex] === date;
    });
    
    if (filteredData.length === 0) {
      return `<p>لا توجد بيانات حضور للتاريخ ${date}</p>`;
    }
    
    // إنشاء التقرير
    let html = `<h3>تقرير الحضور لتاريخ ${date}</h3>`;
    html += `<p>إجمالي الحضور: ${filteredData.length} طالب</p>`;
    html += `<table border="1" cellpadding="5" style="border-collapse: collapse; width: 100%;">`;
    html += `<tr><th>الرقم الجامعي</th><th>اسم الطالب</th><th>الوقت</th><th>الفئة</th></tr>`;
    
    filteredData.forEach(row => {
      html += `<tr>
        <td>${row[2]}</td>
        <td>${row[3]}</td>
        <td>${row[1]}</td>
        <td>${row[4]}</td>
      </tr>`;
    });
    
    html += `</table>`;
    return html;
  } catch (error) {
    console.error('Error in generateAttendanceReport:', error);
    return `<p>حدث خطأ أثناء توليد التقرير: ${error.message}</p>`;
  }
}
function recordAttendance(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    var data = mainSheet.getDataRange().getValues();
    
    var studentName = '';
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        studentName = data[i][2] || 'غير معروف';
        break;
      }
    }
    
    if (!studentName) {
      throw new Error('الرقم الجامعي غير صحيح');
    }
    
    // تسجيل الحضور في ورقة الحضور
    var attendanceSheet = ss.getSheetByName('الحضور');
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      attendanceSheet.getRange(1, 1, 1, 4).setValues([['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب']]);
    }
    
    var now = new Date();
    attendanceSheet.appendRow([
      Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss'),
      studentId,
      studentName
    ]);
    
    return 'تم تسجيل حضور الطالب ' + studentName + ' بنجاح';
  } catch (error) {
    throw new Error('حدث خطأ: ' + error.message);
  }
}

// دالة للحصول على قائمة المواد من ورقة المواد1
function getCoursesList() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var coursesSheet = ss.getSheetByName('المواد1');
    
    if (!coursesSheet) {
      // إذا لم توجد ورقة المواد1، ارجع قائمة افتراضية
      return ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
    }
    
    var data = coursesSheet.getDataRange().getValues();
    var courses = [];
    
    // جمع المواد من العمود الأول (تجاهل الصف الأول إذا كان عناوين)
    var startRow = 0;
    if (data.length > 0 && data[0][0] === 'اسم المادة') {
      startRow = 1; // تخطي الصف الأول إذا كان عناوين
    }
    
    for (var i = startRow; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        courses.push(data[i][0].toString().trim());
      }
    }
    
    return courses.length > 0 ? courses : ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
  } catch (error) {
    console.error('Error in getCoursesList:', error);
    return ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
  }
}

// دالة محسنة لحفظ البيانات في ورقة الحضور وإنشاء ملف إكسل منفصل
function saveAttendanceData(attendanceData, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var attendanceSheet = ss.getSheetByName('الحضور');
    
    // إنشاء ورقة الحضور إذا لم تكن موجودة
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
      attendanceSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      console.log("تم إنشاء ورقة الحضور الجديدة");
    }
    
    // الحصول على آخر صف فارغ
    var lastRow = attendanceSheet.getLastRow();
    var startRow = (lastRow === 0) ? 1 : lastRow + 1;
    
    // إضافة جميع بيانات الحضور
    var newData = [];
    
    attendanceData.forEach(function(record) {
      newData.push([
        record.date,
        record.time,
        record.id,
        record.name,
        record.course,
        record.class
      ]);
    });
    
    if (newData.length > 0) {
      // إضافة البيانات إلى ورقة الحضور الرئيسية
      attendanceSheet.getRange(startRow, 1, newData.length, newData[0].length).setValues(newData);
      console.log("تم حفظ " + newData.length + " سجل في ورقة الحضور");
    }
    
    // إنشاء ملف إكسل منفصل وحفظه في Drive
    var excelFileUrl = createExcelFile(attendanceData, course, classGroup);
    
    // إرجاع النتائج
    return {
      success: true,
      message: "تم حفظ البيانات في ورقة الحضور وإنشاء الملف المنفصل",
      excelUrl: excelFileUrl,
      recordsCount: newData.length,
      course: course,
      class: classGroup
    };
    
  } catch (error) {
    console.error('Error in saveAttendanceData:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء حفظ البيانات: " + error.message,
      error: error.toString()
    };
  }
}

// دالة لإنشاء ملف إكسل منفصل في Drive
function createExcelFile(attendanceData, course, classGroup) {
  try {
    var currentDate = new Date();
    var formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var timeStamp = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'HH-mm');
    
    // إنشاء اسم للملف
    var fileName = 'حضور ' + course + ' - ' + classGroup + ' - ' + formattedDate + ' - ' + timeStamp;
    
    // إنشاء ملف إكسل جديد
    var newSS = SpreadsheetApp.create(fileName);
    var sheet = newSS.getActiveSheet();
    
    // إضافة العناوين
    var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // إضافة البيانات
    var data = [];
    attendanceData.forEach(function(record) {
      data.push([
        record.date,
        record.time,
        record.id,
        record.name,
        record.course,
        record.class
      ]);
    });
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
    // تنسيق الملف
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    sheet.autoResizeColumns(1, headers.length);
    
    // إضافة بعض الإحصائيات
    var statsRow = data.length + 3;
    sheet.getRange(statsRow, 1).setValue('الإحصائيات:');
    sheet.getRange(statsRow, 1).setFontWeight('bold');
    
    sheet.getRange(statsRow + 1, 1).setValue('عدد الطلاب الحاضرين:');
    sheet.getRange(statsRow + 1, 2).setValue(data.length);
    
    sheet.getRange(statsRow + 2, 1).setValue('المادة:');
    sheet.getRange(statsRow + 2, 2).setValue(course);
    
    sheet.getRange(statsRow + 3, 1).setValue('الفئة:');
    sheet.getRange(statsRow + 3, 2).setValue(classGroup);
    
    sheet.getRange(statsRow + 4, 1).setValue('تاريخ الجلسة:');
    sheet.getRange(statsRow + 4, 2).setValue(formattedDate);
    
    // نقل الملف إلى مجلد "تقارير الحضور" أو إنشائه
    var file = DriveApp.getFileById(newSS.getId());
    var folder = getOrCreateAttendanceFolder();
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file); // إزالة من المجلد الرئيسي
    
    // جعل الملف متاحاً للجميع مع رابط
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    console.log("تم إنشاء ملف إكسل: " + fileName);
    return file.getUrl();
    
  } catch (error) {
    console.error('Error creating Excel file:', error);
    throw new Error('حدث خطأ أثناء إنشاء ملف الإكسل: ' + error.message);
  }
}

// دالة للحصول على مجلد التقارير أو إنشائه
function getOrCreateAttendanceFolder() {
  var folderName = 'تقارير الحضور';
  var folders = DriveApp.getFoldersByName(folderName);
  
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return DriveApp.createFolder(folderName);
  }
}

// دالة محسنة لحفظ بيانات الحضور في ورقة الحضور وإنشاء ملف إكسل منفصل
function saveAttendanceData(attendanceData, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var attendanceSheet = ss.getSheetByName('الحضور');
    
    // إنشاء ورقة الحضور إذا لم تكن موجودة
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
      attendanceSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      console.log("تم إنشاء ورقة الحضور الجديدة");
    }
    
    // الحصول على آخر صف فارغ
    var lastRow = attendanceSheet.getLastRow();
    var startRow = (lastRow === 0) ? 1 : lastRow + 1;
    
    // إضافة جميع بيانات الحضور
    var newData = [];
    
    attendanceData.forEach(function(record) {
      newData.push([
        record.date,
        record.time,
        record.id,
        record.name,
        record.course,
        record.class
      ]);
    });
    
    if (newData.length > 0) {
      // إضافة البيانات إلى ورقة الحضور الرئيسية
      attendanceSheet.getRange(startRow, 1, newData.length, newData[0].length).setValues(newData);
      console.log("تم حفظ " + newData.length + " سجل في ورقة الحضور");
    }
    
    // إنشاء ملف إكسل منفصل وحفظه في Drive
    var excelFileUrl = createExcelFile(attendanceData, course, classGroup);
    
    // إرجاع النتائج
    return {
      success: true,
      message: "تم حفظ البيانات في ورقة الحضور وإنشاء الملف المنفصل",
      excelUrl: excelFileUrl,
      recordsCount: newData.length,
      course: course,
      class: classGroup
    };
    
  } catch (error) {
    console.error('Error in saveAttendanceData:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء حفظ البيانات: " + error.message,
      error: error.toString()
    };
  }
}
function getStudentEmail(studentId) {
  const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  const mainSheet = ss.getSheetByName('الطلاب');
  const data = mainSheet.getDataRange().getValues();
  
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] == studentId) {
      // التصحيح: العمود 9 هو العمود J (البريد الإلكتروني)
      return data[i][9] || '';
    }
  }
  
  return '';
}

function sendVerificationCode(email) {
  try {
    console.log("📧 محاولة إرسال رمز تحقق إلى:", email);
    
    // تنظيف البريد الإلكتروني
    email = email.toString().trim().toLowerCase();
    
    if (!email || email === '') {
      console.error("❌ البريد الإلكتروني فارغ");
      return false;
    }
    
    if (!isValidEmail(email)) {
      console.error("❌ البريد الإلكتروني غير صالح:", email);
      return false;
    }
    
    // إنشاء رمز تحقق (6 أرقام)
    const verificationCode = Math.floor(100000 + Math.random() * 900000).toString();
    console.log("🔢 تم إنشاء رمز التحقق:", verificationCode);
    
    // تخزين الرمز مع وقت الانتهاء (30 دقيقة)
    const scriptProperties = PropertiesService.getScriptProperties();
    const expiryTime = new Date().getTime() + (30 * 60 * 1000); // 30 دقيقة
    
    scriptProperties.setProperty(email + '_code', verificationCode);
    scriptProperties.setProperty(email + '_expiry', expiryTime.toString());
    
    console.log("💾 تم تخزين الرمز في PropertiesService");
    
    // محتوى البريد الإلكتروني
    const subject = "رمز استعادة كلمة السر - بوابة الطالب - المعهد التقاني لطب الأسنان";
    
    const body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #f9f9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #4361ee; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة الطالب الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 25px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.05);">
        <h3 style="color: #333; margin-top: 0; text-align: center;">استعادة كلمة السر</h3>
        
        <div style="background: #f5f7ff; padding: 20px; border-radius: 8px; margin: 20px 0; text-align: center;">
          <p style="margin: 0 0 15px 0; font-weight: bold; color: #4361ee;">رمز التحقق الخاص بك</p>
          <div style="font-size: 32px; font-weight: bold; letter-spacing: 8px; color: #4361ee; padding: 15px; background: #e8edff; border-radius: 8px; margin: 10px 0;">
            ${verificationCode}
          </div>
          <p style="margin: 15px 0 0 0; font-size: 14px; color: #666;">صالح لمدة 30 دقيقة</p>
        </div>
        
        <div style="background: #fff5f5; padding: 15px; border-radius: 8px; margin: 20px 0; border-left: 4px solid #ff4757;">
          <p style="margin: 0; color: #ff4757; font-weight: bold;">⚠️ أهمية الأمان</p>
          <p style="margin: 10px 0 0 0; font-size: 14px; color: #666;">
            لا تشارك هذا الرمز مع任何人. فريق الدعم لن يطلب منك هذا الرمز أبداً.
          </p>
        </div>
        
        <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee; text-align: center;">
          <p style="font-size: 12px; color: #999;">هذه رسالة تلقائية، يرجى عدم الرد عليها.</p>
          <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان</p>
        </div>
      </div>
    </div>
    `;
    
    const plainTextBody = `
رمز استعادة كلمة السر: ${verificationCode}

المعهد التقاني لطب الأسنان - بوابة الطالب
صالح لمدة 30 دقيقة

لا تشارك هذا الرمز مع任何人. فريق الدعم لن يطلب منك هذا الرمز أبداً.
    `;
    
    // المحاولة الأولى: استخدام MailApp
    try {
      console.log("🔄 محاولة الإرسال عبر MailApp...");
      MailApp.sendEmail({
        to: email,
        subject: subject,
        htmlBody: body,
        body: plainTextBody
      });
      console.log("✅ تم إرسال البريد الإلكتروني بنجاح عبر MailApp");
      return true;
      
    } catch (mailError) {
      console.warn("⚠️ فشل الإرسال عبر MailApp:", mailError.toString());
      
      // المحاولة الثانية: استخدام GmailApp
      try {
        console.log("🔄 محاولة الإرسال عبر GmailApp...");
        GmailApp.sendEmail(email, subject, plainTextBody, {
          htmlBody: body,
          name: "بوابة الطالب - المعهد التقاني لطب الأسنان"
        });
        console.log("✅ تم إرسال البريد الإلكتروني بنجاح عبر GmailApp");
        return true;
        
      } catch (gmailError) {
        console.error("❌ فشل الإرسال عبر GmailApp:", gmailError.toString());
        
        // المحاولة الثالثة: إرسال بسيط بدون HTML
        try {
          console.log("🔄 محاولة الإرسال بطريقة بسيطة...");
          MailApp.sendEmail(email, subject, plainTextBody);
          console.log("✅ تم إرسال البريد الإلكتروني بنجاح (نسخة نصية فقط)");
          return true;
        } catch (simpleError) {
          console.error("❌ فشل جميع محاولات الإرسال:", simpleError.toString());
          return false;
        }
      }
    }
    
  } catch (error) {
    console.error("❌ خطأ غير متوقع في sendVerificationCode:", error.toString());
    return false;
  }
}
function isValidEmail(email) {
  var re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email);
}

function verifyCode(email, code) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const storedCode = scriptProperties.getProperty(email + '_code');
  const expiry = scriptProperties.getProperty(email + '_expiry');
  
  if (!storedCode || !expiry) {
    return {success: false, message: "الرمز غير صالح أو انتهت صلاحيته"};
  }
  
  if (new Date().getTime() > parseInt(expiry)) {
    return {success: false, message: "انتهت صلاحية الرمز، يرجى طلب رمز جديد"};
  }
  
  if (storedCode !== code) {
    return {success: false, message: "رمز التحقق غير صحيح"};
  }
  
  return {success: true, message: "تم التحقق بنجاح"};
}

function resetPassword(studentId, newPassword) {
  try {
    if (newPassword.length < 6) {
      return {success: false, message: "كلمة السر يجب أن تكون 6 أحرف على الأقل"};
    }
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // تحديث كلمة السر في العمود B (العمود 1)
        mainSheet.getRange(i + 1, 2).setValue(newPassword);
        
        return {success: true, message: "تم تحديث كلمة السر بنجاح"};
      }
    }
    
    return {success: false, message: "لم يتم العثور على الطالب"};
  } catch (error) {
    console.error("Error resetting password:", error);
    return {success: false, message: "حدث خطأ أثناء تحديث كلمة السر"};
  }
}
function checkEmailPermissions() {
  try {
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      subject: "اختبار إرسال البريد",
      body: "هذا بريد اختباري للتحقق من صلاحيات الإرسال"
    });
    return "✅ تم إرسال البريد الاختباري بنجاح";
  } catch (error) {
    return "❌ خطأ في الإرسال: " + error.toString();
  }
}

// دالة لاستخراج المحاضرات لكل يوم من التنسيق الجديد
function extractDailySchedule(headers, scheduleRow) {
  var days = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس'];
  var result = {};
  
  days.forEach(function(day) {
    result[day.toLowerCase()] = []; // مصفوفة للمحاضرات المتعددة
    
    // البحث عن جميع الأعمدة الخاصة بهذا اليوم
    for (var i = 0; i < headers.length; i++) {
      if (headers[i] && headers[i].toString().includes(day)) {
        var lecture = scheduleRow[i] || '';
        if (lecture && lecture.toString().trim() !== '') {
          result[day.toLowerCase()].push(lecture);
        }
      }
    }
    
    // إذا ما في محاضرات، نضيف رسالة افتراضية
    if (result[day.toLowerCase()].length === 0) {
      result[day.toLowerCase()] = ['لا يوجد دوام'];
    }
  });
  
  return result;
}

// دالة لإنشاء جدول متقدم بدعم محاضرات متعددة
function createAdvancedScheduleSheet(ss) {
  var scheduleSheet = ss.insertSheet('برنامج_الدوام');
  
  // العناوين المتقدمة (3 محاضرات لكل يوم)
  var headers = ['الفئة'];
  var days = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس'];
  
  days.forEach(function(day) {
    for (var i = 1; i <= 4; i++) { // حتى 4 محاضرات في اليوم
      headers.push(day + '-' + i);
    }
  });
  
  scheduleSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // تنسيق
  scheduleSheet.getRange(1, 1, 1, headers.length)
    .setBackground('#4CAF50')
    .setFontColor('white')
    .setFontWeight('bold');
  
  scheduleSheet.setFrozenRows(1);
  scheduleSheet.autoResizeColumns(1, headers.length);
  
  return scheduleSheet;
}

// دالة لملء الجدول المتقدم ببيانات افتراضية
function fillAdvancedScheduleData(sheet) {
  var defaultData = [
    // الفئة أ
    [
      'أ', 
      // الأحد (4 محاضرات)
      'تشريح الأسنان 8:00-9:00', 'مواد وقائية 9:30-10:30', 'عملي تشريح 11:00-12:00', 'محاضرة عامة 13:00-14:00',
      // الإثنين
      'علم الأدوية 8:00-9:00', 'عملي مواد 9:30-10:30', 'محاضرة تثقيفية 11:00-12:00', '',
      // الثلاثاء  
      'علم الأمراض 8:00-9:00', 'عملي أدوية 9:30-10:30', '', '',
      // الأربعاء
      'استعاضة صناعية 8:00-9:00', 'عملي أمراض 9:30-10:30', 'ندوة طبية 11:00-12:00', '',
      // الخميس
      'إجازة', '', '', ''
    ],
    // الفئة ب
    [
      'ب',
      'تشريح الأسنان 10:00-11:00', 'مواد وقائية 11:30-12:30', 'عملي تشريح 13:00-14:00', '',
      'علم الأدوية 10:00-11:00', 'عملي مواد 11:30-12:30', '', '',
      'علم الأمراض 10:00-11:00', 'عملي أدوية 11:30-12:30', '', '',
      'استعاضة صناعية 10:00-11:00', 'عملي أمراض 11:30-12:30', '', '',
      'إجازة', '', '', ''
    ]
  ];
  
  sheet.getRange(2, 1, defaultData.length, defaultData[0].length).setValues(defaultData);
}

// دالة لإنشاء جدول افتراضي متقدم
function createAdvancedDefaultScheduleForClass(studentClass) {
  var defaultSchedules = {
    'أ': [
      'أ', 
      'تشريح الأسنان 8:00-9:00', 'مواد وقائية 9:30-10:30', 'عملي تشريح 11:00-12:00', '',
      'علم الأدوية 8:00-9:00', 'عملي مواد 9:30-10:30', '', '',
      'علم الأمراض 8:00-9:00', 'عملي أدوية 9:30-10:30', '', '',
      'استعاضة صناعية 8:00-9:00', 'عملي أمراض 9:30-10:30', '', '',
      'إجازة', '', '', ''
    ],
    'ب': [
      'ب',
      'تشريح الأسنان 10:00-11:00', 'مواد وقائية 11:30-12:30', 'عملي تشريح 13:00-14:00', '',
      'علم الأدوية 10:00-11:00', 'عملي مواد 11:30-12:30', '', '',
      'علم الأمراض 10:00-11:00', 'عملي أدوية 11:30-12:30', '', '',
      'استعاضة صناعية 10:00-11:00', 'عملي أمراض 11:30-12:30', '', '',
      'إجازة', '', '', ''
    ]
  };
  
  return defaultSchedules[studentClass] || defaultSchedules['أ'];
}
// دالة لتسجيل إنذار الغياب التلقائي
function registerAbsenceWarning(absentStudents, course, date) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    // إنشاء ورقة الإنذارات إذا لم تكن موجودة
    if (!warningsSheet) {
      warningsSheet = ss.insertSheet('الانذارات');
      var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ', 'المادة', 'تم الإرسال'];
      warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      warningsSheet.setFrozenRows(1);
    }
    
    var newWarnings = [];
    
    absentStudents.forEach(function(student) {
      var warning = [
        student.id,
        student.name,
        'انذار غياب',
        'غياب غير مبرر',
        `غياب عن محاضرة مادة ${course} بتاريخ ${date}`,
        new Date(),
        course,
        'لا'
      ];
      newWarnings.push(warning);
    });
    
    if (newWarnings.length > 0) {
      warningsSheet.getRange(warningsSheet.getLastRow() + 1, 1, newWarnings.length, newWarnings[0].length)
        .setValues(newWarnings);
    }
    
    // تسجيل الإجراء في السجل
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'بوابة الحضور';
    
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'تسجيل إنذارات غياب',
      '',
      '',
      `تم تسجيل ${newWarnings.length} إنذار غياب لمادة ${course}`,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    return {
      success: true,
      message: `تم تسجيل ${newWarnings.length} إنذار غياب بنجاح`
    };
    
  } catch (error) {
    console.error('Error in registerAbsenceWarning:', error);
    return {
      success: false,
      message: 'حدث خطأ أثناء تسجيل إنذارات الغياب: ' + error.message
    };
  }
}

// دالة محسنة لحفظ بيانات الحضور مع تسجيل الغياب التلقائي
function saveAttendanceDataWithAbsence(attendanceData, course, classGroup, presentStudentIds) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // 1. حفظ بيانات الحضور في ورقة الحضور
    var attendanceResult = saveAttendanceData(attendanceData, course, classGroup);
    
    if (!attendanceResult.success) {
      return attendanceResult;
    }
    
    // 2. الحصول على قائمة جميع الطلاب في الفئة
    var allStudents = getStudentsByClass(classGroup);
    
    // 3. تحديد الطلاب الغائبين
    var absentStudents = allStudents.filter(function(student) {
      return !presentStudentIds.includes(student.id);
    });
    
    // 4. تسجيل إنذارات الغياب إذا كان هناك غياب
    if (absentStudents.length > 0) {
      var currentDate = new Date().toLocaleDateString('ar-EG');
      var absenceResult = registerAbsenceWarning(absentStudents, course, currentDate);
      
      attendanceResult.absenceReport = {
        absentCount: absentStudents.length,
        absenceMessage: absenceResult.message,
        absentStudents: absentStudents
      };
    } else {
      attendanceResult.absenceReport = {
        absentCount: 0,
        absenceMessage: "لا يوجد غياب",
        absentStudents: []
      };
    }
    
    return attendanceResult;
    
  } catch (error) {
    console.error('Error in saveAttendanceDataWithAbsence:', error);
    return {
      success: false,
      message: 'حدث خطأ أثناء حفظ البيانات: ' + error.message
    };
  }
}

// معالجة حفظ الحضور مع الغياب
function handleSaveAttendanceWithAbsence(e) {
  try {
    var attendanceData = JSON.parse(e.parameter.attendanceData || '[]');
    var course = e.parameter.course;
    var classGroup = e.parameter.classGroup;
    var presentStudentIds = JSON.parse(e.parameter.presentStudentIds || '[]');
    
    var result = saveAttendanceDataWithAbsence(attendanceData, course, classGroup, presentStudentIds);
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in handleSaveAttendanceWithAbsence:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'حدث خطأ: ' + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
// عرض جميع الإنذارات
function viewAllWarnings() {
  google.script.run.withSuccessHandler(function(result) {
    if (result.success) {
      // عرض الإنذارات في نافذة منبثقة
      const popup = window.open('', 'سجل الإنذارات', 'width=800,height=600');
      popup.document.write(`
        <html dir="rtl">
          <head>
            <title>سجل الإنذارات</title>
            <style>
              body { font-family: 'Tajawal', sans-serif; padding: 20px; background: #f5f5f5; }
              .container { background: white; padding: 20px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
              table { width: 100%; border-collapse: collapse; margin-top: 15px; }
              th, td { padding: 12px; text-align: right; border-bottom: 1px solid #ddd; }
              th { background: #f44336; color: white; }
              tr:hover { background: #f5f5f5; }
            </style>
          </head>
          <body>
            <div class="container">
              <h2 style="color: #f44336; text-align: center;">سجل الإنذارات</h2>
              <table>
                <tr>
                  <th>الرقم الجامعي</th>
                  <th>اسم الطالب</th>
                  <th>نوع الإنذار</th>
                  <th>السبب</th>
                  <th>التاريخ</th>
                  <th>المادة</th>
                </tr>
                ${result.data.map(warning => `
                  <tr>
                    <td>${warning.studentId}</td>
                    <td>${warning.studentName}</td>
                    <td>${warning.type}</td>
                    <td>${warning.reason}</td>
                    <td>${warning.date}</td>
                    <td>${warning.details}</td>
                  </tr>
                `).join('')}
              </table>
            </div>
          </body>
        </html>
      `);
    } else {
      showAlert('❌ ' + result.message, 'error');
    }
  }).withFailureHandler(function(error) {
    showAlert('❌ حدث خطأ: ' + error.message, 'error');
  }).getAllWarnings();
}

// دالة التصدير المحسنة
function exportAttendance() {
  if (attendanceData.length === 0) {
    if (!confirm('لم يتم تسجيل أي حضور. هل تريد المتابعة وتسجيل الغياب للجميع؟')) {
      return;
    }
  }
  
  showAlert('جاري حفظ البيانات وتسجيل الغياب التلقائي...', 'info');
  
  // تعطيل الزر أثناء المعالجة
  const exportBtn = document.querySelector('.export-btn');
  const originalText = exportBtn.innerHTML;
  exportBtn.disabled = true;
  exportBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> جاري المعالجة...';
  
  // إرسال البيانات إلى السيرفر
  google.script.run
    .withSuccessHandler(function(result) {
      // إعادة تمكين الزر
      exportBtn.disabled = false;
      exportBtn.innerHTML = originalText;
      
      if (result.success) {
        showSuccessReport(result);
      } else {
        showAlert('❌ فشل في حفظ البيانات: ' + result.message, 'error');
      }
    })
    .withFailureHandler(function(error) {
      // إعادة تمكين الزر في حالة الخطأ
      exportBtn.disabled = false;
      exportBtn.innerHTML = originalText;
      showAlert('❌ حدث خطأ أثناء التصدير: ' + error.message, 'error');
    })
    .saveAttendanceAndRegisterAbsence(attendanceData, currentCourse, currentClass);
}

// دالة لعرض تقرير النجاح
function showSuccessReport(result) {
  var successMessage = `
    <div style="text-align: right; line-height: 1.8;">
      <h4 style="color: #2e7d32; margin-bottom: 15px;">✅ تمت العملية بنجاح</h4>
      <div style="background: #e8f5e9; padding: 15px; border-radius: 8px; margin-bottom: 15px;">
        <strong>📊 إحصائيات الجلسة:</strong><br>
        • المادة: ${result.course}<br>
        • الفئة: ${result.class}<br>
        • عدد الحاضرين: ${result.recordsCount} طالب<br>
        • عدد الغائبين: ${result.absenceReport.absentCount} طالب<br>
      </div>
  `;
  
  // إضافة تفاصيل الغياب إذا وجد
  if (result.absenceReport.absentCount > 0) {
    successMessage += `
      <div style="background: #fff3cd; padding: 15px; border-radius: 8px; margin-bottom: 15px;">
        <strong>⚠️ إنذارات الغياب التلقائية:</strong><br>
        • تم تسجيل ${result.absenceReport.absentCount} إنذار غياب<br>
        • تم حفظها في ورقة "الانذارات"<br>
        <div style="margin-top: 10px; font-size: 14px; color: #856404;">
          <strong>الطلاب الغائبون:</strong><br>
          ${result.absenceReport.absentStudents.map((student, index) => 
            `${index + 1}. ${student.name} (${student.id})`).join('<br>')}
        </div>
      </div>
    `;
  }
  
  successMessage += `
      <div style="text-align: center; margin-top: 15px;">
        <a href="${result.excelUrl}" target="_blank" 
           style="display: inline-block; background: #4CAF50; color: white; 
                  padding: 12px 20px; border-radius: 6px; text-decoration: none; 
                  font-weight: bold; margin: 5px;">
          📥 تحميل ملف الإكسل
        </a>
        <button onclick="viewWarningsSheet()" 
                style="background: #f44336; color: white; border: none; 
                       padding: 12px 20px; border-radius: 6px; cursor: pointer; 
                       font-weight: bold; margin: 5px;">
          📋 فتح ورقة الإنذارات
        </button>
      </div>
    </div>
  `;
  
  showAlert(successMessage, 'success');
  
  // حفظ النتيجة للعرض لاحقاً
  window.lastResult = result;
  
  // إعادة تعيين الجلسة بعد 10 ثواني
  setTimeout(resetSession, 10000);
}

// دالة لفتح ورقة الإنذارات مباشرة
function viewWarningsSheet() {
  var ssUrl = 'https://docs.google.com/spreadsheets/d/1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k/edit#gid=';
  
  // محاولة العثور على ID ورقة الإنذارات
  google.script.run.withSuccessHandler(function(result) {
    if (result.success && result.sheetId) {
      window.open(ssUrl + result.sheetId, '_blank');
    } else {
      // إذا لم نجد ID الورقة، نفتح الورقة الرئيسية
      window.open('https://docs.google.com/spreadsheets/d/1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k/edit', '_blank');
    }
  }).getWarningsSheetId();
}

// الدالة الأساسية لتسجيل الغياب التلقائي
function registerAutomaticAbsence(classGroup, course, presentStudents) {
  try {
    console.log('بدء تسجيل الغياب التلقائي للفئة:', classGroup);
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب جميع الطلاب في الفئة
    var allStudents = getStudentsByClass(classGroup);
    console.log('الطلاب في الفئة ' + classGroup + ': ' + allStudents.length);
    
    // استخراج أرقام الطلاب الحاضرين
    var presentStudentIds = presentStudents.map(function(student) {
      return student.id.toString();
    });
    console.log('الطلاب الحاضرين: ' + presentStudentIds.length);
    
    // تحديد الطلاب الغائبين
    var absentStudents = allStudents.filter(function(student) {
      return !presentStudentIds.includes(student.id.toString());
    });
    console.log('الطلاب الغائبين: ' + absentStudents.length);
    
    // تسجيل الإنذارات إذا كان هناك غياب
    if (absentStudents.length > 0) {
      var warningsAdded = addAbsenceWarnings(absentStudents, course, classGroup);
      console.log('تم تسجيل ' + warningsAdded + ' إنذار غياب');
      
      return {
        absentCount: absentStudents.length,
        message: "تم تسجيل " + absentStudents.length + " إنذار غياب تلقائي",
        absentStudents: absentStudents,
        warningsAdded: warningsAdded
      };
    }
    
    return {
      absentCount: 0,
      message: "لا يوجد غياب - جميع الطلاب حاضرون",
      absentStudents: []
    };
    
  } catch (error) {
    console.error('خطأ في registerAutomaticAbsence:', error);
    return {
      absentCount: 0,
      message: "خطأ في تسجيل الغياب: " + error.message,
      absentStudents: []
    };
  }
}

// دالة إضافة إنذارات الغياب إلى ورقة الإنذارات
function addAbsenceWarnings(absentStudents, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    // إنشاء ورقة الإنذارات إذا لم تكن موجودة
    if (!warningsSheet) {
      warningsSheet = ss.insertSheet('الانذارات');
      var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ', 'المادة', 'الفئة'];
      warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      warningsSheet.setFrozenRows(1);
      console.log('تم إنشاء ورقة الإنذارات الجديدة');
    }
    
    var currentDate = new Date().toLocaleDateString('ar-EG');
    var newWarnings = [];
    
    absentStudents.forEach(function(student) {
      var warning = [
        student.id,
        student.name,
        'انذار غياب',
        'غياب غير مبرر',
        'غياب عن محاضرة - ' + course,
        currentDate,
        course,
        classGroup
      ];
      newWarnings.push(warning);
    });
    
    // إضافة الإنذارات إلى الورقة
    if (newWarnings.length > 0) {
      var lastRow = warningsSheet.getLastRow();
      warningsSheet.getRange(lastRow + 1, 1, newWarnings.length, newWarnings[0].length)
        .setValues(newWarnings);
      
      console.log('تم إضافة ' + newWarnings.length + ' إنذار إلى ورقة الإنذارات');
      
      // تسجيل في سجل البوابة
      logSystemAction('تسجيل غياب تلقائي', 
        `تم تسجيل ${newWarnings.length} إنذار غياب للفئة ${classGroup} في مادة ${course}`);
      
      return newWarnings.length;
    }
    
    return 0;
    
  } catch (error) {
    console.error('خطأ في addAbsenceWarnings:', error);
    throw error;
  }
}

// دالة مساعدة لتسجيل الإجراءات في السجل
function logSystemAction(action, details) {
  try {
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      action,
      '',
      '',
      details,
      'بوابة الحضور التلقائي'
    ];
    logSheet.appendRow(logData);
  } catch (error) {
    console.error('خطأ في تسجيل السجل:', error);
  }
}

// دالة إنشاء ملف Excel
function createAttendanceExcelFile(attendanceData, course, classGroup) {
  try {
    var currentDate = new Date();
    var formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var fileName = 'حضور ' + course + ' - ' + classGroup + ' - ' + formattedDate;
    
    var newSS = SpreadsheetApp.create(fileName);
    var sheet = newSS.getActiveSheet();
    
    // العناوين
    var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // البيانات
    var data = [];
    var currentTime = new Date().toLocaleTimeString('ar-EG');
    
    attendanceData.forEach(function(record) {
      data.push([
        formattedDate,
        currentTime,
        record.id,
        record.name,
        course,
        classGroup
      ]);
    });
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
    // التنسيق
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    sheet.autoResizeColumns(1, headers.length);
    
    // نقل الملف إلى مجلد التقارير
    var file = DriveApp.getFileById(newSS.getId());
    var folder = getOrCreateAttendanceFolder();
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
    
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return { url: file.getUrl(), name: fileName };
    
  } catch (error) {
    console.error('خطأ في createAttendanceExcelFile:', error);
    return { url: '', name: '' };
  }
}

// دالة الحصول على ID ورقة الإنذارات
function getWarningsSheetId() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    if (warningsSheet) {
      return {
        success: true,
        sheetId: warningsSheet.getSheetId(),
        message: 'تم العثور على ورقة الإنذارات'
      };
    }
    
    return {
      success: false,
      message: 'ورقة الإنذارات غير موجودة'
    };
    
  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

// دالة إنشاء مجلد التقارير
function getOrCreateAttendanceFolder() {
  try {
    var folderName = "تقارير الحضور";
    var folders = DriveApp.getFoldersByName(folderName);
    
    if (folders.hasNext()) {
      return folders.next();
    } else {
      return DriveApp.createFolder(folderName);
    }
  } catch (error) {
    console.error('خطأ في getOrCreateAttendanceFolder:', error);
    throw error;
  }
}

// دالة جلب قائمة المواد
function getCoursesList() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var coursesSheet = ss.getSheetByName('المواد1');
    
    if (!coursesSheet) {
      // إذا لم توجد ورقة المواد1، ارجع قائمة افتراضية
      return ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
    }
    
    var data = coursesSheet.getDataRange().getValues();
    var courses = [];
    
    // جمع المواد من العمود الأول (تجاهل الصف الأول إذا كان عناوين)
    var startRow = 0;
    if (data.length > 0 && data[0][0] === 'اسم المادة') {
      startRow = 1; // تخطي الصف الأول إذا كان عناوين
    }
    
    for (var i = startRow; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        courses.push(data[i][0].toString().trim());
      }
    }
    
    return courses.length > 0 ? courses : ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
  } catch (error) {
    console.error('Error in getCoursesList:', error);
    return ['تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 'علم الأمراض', 'الاستعاضة الصناعية'];
  }
}

// دالة التحقق من الطالب
function getStudentData(studentId, expectedClass) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
        const studentClass = data[i][10] || '';
        
        // إذا كانت هناك فئة متوقعة والتحقق منها
        if (expectedClass && studentClass !== expectedClass) {
          return {
            error: true,
            message: `❌ هذا الطالب ينتمي إلى الفئة ${studentClass} وليس ${expectedClass}`
          };
        }
        
        const fullName = (data[i][2] || '') + 
                        (data[i][3] ? ' ' + data[i][3] : '') + 
                        (data[i][4] ? ' ' + data[i][4] : '');
        
        return {
          id: data[i][0],
          name: fullName.trim(),
          class: studentClass,
          error: false
        };
      }
    }
    
    return {
      error: true,
      message: "❌ الرقم الجامعي غير صحيح"
    };
    
  } catch (error) {
    console.error('Error in getStudentData:', error);
    return {
      error: true,
      message: "❌ حدث خطأ في البوابة: " + error.message
    };
  }
}

// دالة إعداد سجل البوابة
function setupLogSheet() {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var logSheet = ss.getSheetByName('السجل');
  
  if (!logSheet) {
    logSheet = ss.insertSheet('السجل');
    var headers = [
      'التاريخ والوقت',
      'نوع الإجراء',
      'الرقم الجامعي',
      'اسم الطالب',
      'التفاصيل',
      'المشرف المسؤول'
    ];
    logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    logSheet.setFrozenRows(1);
  }
  
  return logSheet;
}
// دالة لعرض صفحة الدعم التقني
function showTechnicalSupport() {
  var template = HtmlService.createTemplateFromFile('technical-support');
  return template.evaluate()
    .setTitle('الدعم التقني - بوابة الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// دالة لجلب بيانات الطالب للدعم التقني
function getStudentDataForSupport(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // إنشاء الاسم الثلاثي
        const fullName = data[i][2] + 
                        (data[i][3] ? ' ' + data[i][3] : '') + 
                        (data[i][4] ? ' ' + data[i][4] : '');
        
        return {
          success: true,
          studentId: studentId,
          fullName: fullName,
          department: data[i][5] || '',
          email: data[i][9] || '',
          phone: data[i][6] || '',
          studentClass: data[i][10] || '',
          registrationType: data[i][7] || '',
          note: data[i][8] || ''
        };
      }
    }
    
    return {
      error: true,
      message: "لم يتم العثور على الطالب بالرقم الجامعي المحدد"
    };
    
  } catch (error) {
    console.error('Error in getStudentDataForSupport:', error);
    return {
      error: true,
      message: "حدث خطأ أثناء جلب بيانات الطالب: " + error.message
    };
  }
}

// دالة لتسجيل طلب الدعم التقني
function submitTechnicalSupportRequest(requestData) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = getOrCreateSupportSheet();
    
    // الحصول على اسم الطالب
    const studentData = getStudentDataForSupport(requestData.studentId);
    const studentName = studentData.fullName || 'غير معروف';
    
    // إنشاء طلب جديد
    const newRequest = [
      new Date(), // التاريخ
      requestData.studentId, // الرقم الجامعي
      studentName, // اسم الطالب
      'مشكلة تقنية', // نوع الطلب
      requestData.problemType, // نوع المشكلة
      requestData.problemDescription, // وصف المشكلة
      requestData.priority, // الأولوية
      'معلق', // الحالة
      '', // الرد
      '', // المشرف المسؤول
      '' // تاريخ الحل
    ];
    
    // إضافة الطلب إلى الورقة
    supportSheet.appendRow(newRequest);
    
    // تسجيل في سجل البوابة
    logSystemAction('طلب دعم تقني', 
      `تم تسجيل طلب دعم تقني للطالب ${studentName} (${requestData.studentId}) - المشكلة: ${requestData.problemType}`);
    
    return {
      success: true,
      message: "تم تسجيل الطلب بنجاح برقم: " + supportSheet.getLastRow()
    };
    
  } catch (error) {
    console.error('Error in submitTechnicalSupportRequest:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء تسجيل الطلب: " + error.message
    };
  }
}

// دالة لتسجيل طلب إنشاء حساب
function submitAccountCreationRequest(requestData) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = getOrCreateSupportSheet();
    
    // إنشاء طلب جديد
    const newRequest = [
      new Date(), // التاريخ
      requestData.studentId, // الرقم الجامعي
      requestData.fullName, // اسم الطالب
      'إنشاء حساب', // نوع الطلب
      'طلب إنشاء حساب جديد', // نوع المشكلة
      requestData.notes || 'طلب إنشاء حساب طالب جديد', // الوصف
      'متوسطة', // الأولوية
      'معلق', // الحالة
      '', // الرد
      '', // المشرف المسؤول
      '', // تاريخ الحل
      requestData.email, // البريد الإلكتروني
      requestData.department, // القسم
      requestData.phone // رقم الهاتف
    ];
    
    // إضافة الطلب إلى الورقة
    supportSheet.appendRow(newRequest);
    
    // تسجيل في سجل البوابة
    logSystemAction('طلب إنشاء حساب', 
      `تم تقديم طلب إنشاء حساب للطالب ${requestData.fullName} (${requestData.studentId})`);
    
    return {
      success: true,
      message: "تم تقديم طلب إنشاء الحساب بنجاح"
    };
    
  } catch (error) {
    console.error('Error in submitAccountCreationRequest:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء تقديم الطلب: " + error.message
    };
  }
}

// دالة لجلب طلبات الطالب
function getStudentTickets(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = ss.getSheetByName('طلبات_الدعم');
    
    if (!supportSheet) {
      return [];
    }
    
    const data = supportSheet.getDataRange().getValues();
    const tickets = [];
    
    // تخطي الصف الأول (العناوين)
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString() === studentId.toString()) {
        const ticket = {
          date: Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm'),
          studentId: data[i][1],
          studentName: data[i][2],
          type: data[i][3],
          problemType: data[i][4],
          description: data[i][5],
          priority: data[i][6],
          status: data[i][7],
          response: data[i][8],
          admin: data[i][9],
          resolvedDate: data[i][10] ? Utilities.formatDate(data[i][10], Session.getScriptTimeZone(), 'yyyy/MM/dd') : ''
        };
        tickets.push(ticket);
      }
    }
    
    // ترتيب الطلبات من الأحدث إلى الأقدم
    tickets.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    return tickets;
    
  } catch (error) {
    console.error('Error in getStudentTickets:', error);
    return [];
  }
}

// دالة لإنشاء أو جلب ورقة طلبات الدعم
function getOrCreateSupportSheet() {
  const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  let supportSheet = ss.getSheetByName('طلبات_الدعم');
  
  if (!supportSheet) {
    supportSheet = ss.insertSheet('طلبات_الدعم');
    
    // إنشاء العناوين
    const headers = [
      'تاريخ الطلب',
      'الرقم الجامعي',
      'اسم الطالب',
      'نوع الطلب',
      'نوع المشكلة',
      'وصف المشكلة',
      'الأولوية',
      'الحالة',
      'رد الدعم',
      'المشرف المسؤول',
      'تاريخ الحل',
      'البريد الإلكتروني',
      'القسم',
      'رقم الهاتف'
    ];
    
    supportSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // تنسيق الورقة
    supportSheet.setFrozenRows(1);
    supportSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    supportSheet.autoResizeColumns(1, headers.length);
    
    // حماية الورقة (يمكن للمشرفين فقط التعديل)
    const protection = supportSheet.protect();
    protection.setDescription('ورقة طلبات الدعم - للمشرفين فقط');
    protection.setWarningOnly(true);
  }
  
  return supportSheet;
}

// دالة مساعدة لتسجيل الإجراءات في السجل
function logSystemAction(action, details) {
  try {
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      action,
      '',
      '',
      details,
      'بوابة الدعم التقني'
    ];
    logSheet.appendRow(logData);
  } catch (error) {
    console.error('Error logging system action:', error);
  }
}
// دالة للتحقق من وجود الطالب
function checkStudentExists(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
        // الطالب موجود
        const fullName = data[i][2] + 
                        (data[i][3] ? ' ' + data[i][3] : '') + 
                        (data[i][4] ? ' ' + data[i][4] : '');
        
        return {
          exists: true,
          studentId: studentId,
          studentName: fullName.trim(),
          department: data[i][5] || '',
          email: data[i][9] || '',
          phone: data[i][6] || '',
          studentClass: data[i][10] || '',
          registrationType: data[i][7] || '',
          studentStatus: data[i][12] || '' // حالة الطالب في العمود M
        };
      }
    }
    
    // الطالب غير موجود
    return {
      exists: false,
      studentId: studentId
    };
    
  } catch (error) {
    console.error('Error in checkStudentExists:', error);
    return {
      exists: false,
      studentId: studentId,
      error: error.message
    };
  }
}

// دالة محسنة لتسجيل طلب إنشاء حساب
function submitAccountCreationRequest(requestData) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = getOrCreateSupportSheet();
    
    // التحقق مرة أخرى من أن الطالب غير موجود
    const checkResult = checkStudentExists(requestData.studentId);
    if (checkResult.exists) {
      return {
        success: false,
        message: "الرقم الجامعي مسجل مسبقاً في البوابة"
      };
    }
    
    // إنشاء طلب جديد
    const newRequest = [
      new Date(), // التاريخ
      requestData.studentId, // الرقم الجامعي
      requestData.fullName, // اسم الطالب
      'إنشاء حساب', // نوع الطلب
      'طلب إنشاء حساب جديد', // نوع المشكلة
      requestData.notes || 'طلب إنشاء حساب طالب جديد', // الوصف
      'متوسطة', // الأولوية
      'معلق', // الحالة
      '', // الرد
      '', // المشرف المسؤول
      '', // تاريخ الحل
      requestData.email, // البريد الإلكتروني
      requestData.department, // القسم
      requestData.phone, // رقم الهاتف
      requestData.studentStatus, // حالة الطالب
      requestData.registrationType, // نوع التسجيل
      requestData.studentClass // الفئة الدراسية
    ];
    
    // إضافة الطلب إلى الورقة
    supportSheet.appendRow(newRequest);
    
    // تسجيل في سجل البوابة
    logSystemAction('طلب إنشاء حساب', 
      `تم تقديم طلب إنشاء حساب للطالب ${requestData.fullName} (${requestData.studentId}) - الحالة: ${requestData.studentStatus} - النوع: ${requestData.registrationType}`);
    
    return {
      success: true,
      message: "تم تقديم طلب إنشاء الحساب بنجاح"
    };
    
  } catch (error) {
    console.error('Error in submitAccountCreationRequest:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء تقديم الطلب: " + error.message
    };
  }
}

// دالة لجلب جميع طلبات الدعم للمشرفين
function getAllSupportTickets(filters = {}) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = ss.getSheetByName('طلبات_الدعم');
    
    if (!supportSheet) {
      return [];
    }
    
    const data = supportSheet.getDataRange().getValues();
    const tickets = [];
    
    // تخطي الصف الأول (العناوين)
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue; // تخطي الصفوف الفارغة
      
      const ticketDate = new Date(data[i][0]);
      const ticket = {
        id: i, // رقم الصف كمعرف
        date: Utilities.formatDate(ticketDate, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm'),
        studentId: data[i][1] || '',
        studentName: data[i][2] || '',
        type: data[i][3] || '',
        problemType: data[i][4] || '',
        description: data[i][5] || '',
        priority: data[i][6] || 'متوسطة',
        status: data[i][7] || 'معلق',
        response: data[i][8] || '',
        admin: data[i][9] || '',
        resolvedDate: data[i][10] || '',
        email: data[i][11] || '',
        department: data[i][12] || '',
        phone: data[i][13] || '',
        studentStatus: data[i][14] || '',
        registrationType: data[i][15] || '',
        studentClass: data[i][16] || ''
      };
      
      // تطبيق الفلاتر
      let matchesFilter = true;
      
      if (filters.status && ticket.status !== filters.status) {
        matchesFilter = false;
      }
      
      if (filters.type && ticket.type !== filters.type) {
        matchesFilter = false;
      }
      
      if (filters.priority && ticket.priority !== filters.priority) {
        matchesFilter = false;
      }
      
      if (filters.search) {
        const searchTerm = filters.search.toLowerCase();
        const searchable = [
          ticket.studentId, 
          ticket.studentName, 
          ticket.problemType,
          ticket.description
        ].join(' ').toLowerCase();
        
        if (!searchable.includes(searchTerm)) {
          matchesFilter = false;
        }
      }
      
      if (filters.dateFrom) {
        const filterDate = new Date(filters.dateFrom);
        if (ticketDate < filterDate) {
          matchesFilter = false;
        }
      }
      
      if (filters.dateTo) {
        const filterDate = new Date(filters.dateTo);
        filterDate.setDate(filterDate.getDate() + 1); // تضمين اليوم المحدد
        if (ticketDate >= filterDate) {
          matchesFilter = false;
        }
      }
      
      if (matchesFilter) {
        tickets.push(ticket);
      }
    }
    
    // ترتيب الطلبات من الأحدث إلى الأقدم
    tickets.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    return tickets;
    
  } catch (error) {
    console.error('Error in getAllSupportTickets:', error);
    return [];
  }
}

// دالة لتحديث طلب الدعم
function updateSupportTicket(ticketId, response, status) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const supportSheet = ss.getSheetByName('طلبات_الدعم');
    
    if (!supportSheet) {
      return {
        success: false,
        message: "ورقة طلبات الدعم غير موجودة"
      };
    }
    
    const row = parseInt(ticketId) + 1; // +1 لأن الصف الأول عناوين
    
    if (row > supportSheet.getLastRow()) {
      return {
        success: false,
        message: "الطلب غير موجود"
      };
    }
    
    // جلب اسم المشرف الحالي
    const scriptProperties = PropertiesService.getScriptProperties();
    const currentUser = scriptProperties.getProperty('current_user') || 'مشرف بوابة';
    
    // تحديث البيانات
    supportSheet.getRange(row, 9).setValue(response); // الرد
    supportSheet.getRange(row, 8).setValue(status); // الحالة
    supportSheet.getRange(row, 10).setValue(currentUser); // المشرف المسؤول
    
    if (status === 'تم الحل') {
      supportSheet.getRange(row, 11).setValue(new Date()); // تاريخ الحل
    }
    
    // تسجيل في سجل البوابة
    logSystemAction('تحديث طلب دعم', 
      `تم تحديث الطلب ${ticketId} - الحالة: ${status} - المشرف: ${currentUser}`);
    
    return {
      success: true,
      message: "تم تحديث الطلب بنجاح"
    };
    
  } catch (error) {
    console.error('Error in updateSupportTicket:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء تحديث الطلب: " + error.message
    };
  }
}

// دالة لعرض صفحة إدارة الدعم
function showSupportAdmin() {
  var template = HtmlService.createTemplateFromFile('support-admin');
  return template.evaluate()
    .setTitle('إدارة الدعم التقني - بوابة الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// دالة محسنة لإنشاء ورقة طلبات الدعم
function getOrCreateSupportSheet() {
  const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  let supportSheet = ss.getSheetByName('طلبات_الدعم');
  
  if (!supportSheet) {
    supportSheet = ss.insertSheet('طلبات_الدعم');
    
    // إنشاء العناوين المحسنة
    const headers = [
      'تاريخ الطلب',
      'الرقم الجامعي',
      'اسم الطالب',
      'نوع الطلب',
      'نوع المشكلة',
      'وصف المشكلة',
      'الأولوية',
      'الحالة',
      'رد الدعم',
      'المشرف المسؤول',
      'تاريخ الحل',
      'البريد الإلكتروني',
      'القسم',
      'رقم الهاتف',
      'حالة الطالب', // جديد
      'نوع التسجيل', // جديد
      'الفئة الدراسية' // جديد
    ];
    
    supportSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // تنسيق الورقة
    supportSheet.setFrozenRows(1);
    supportSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    supportSheet.autoResizeColumns(1, headers.length);
    
    // حماية الورقة (يمكن للمشرفين فقط التعديل)
    const protection = supportSheet.protect();
    protection.setDescription('ورقة طلبات الدعم - للمشرفين فقط');
    protection.setWarningOnly(true);
  }
  
  return supportSheet;
}

// دالة لجلب الاسم المعروض للمادة من ورقة المواد1
function getCourseDisplayName(courseCode) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var coursesSheet = ss.getSheetByName('المواد1');
    
    if (!coursesSheet) {
      return courseCode; // إذا لم توجد الورقة، ارجع الاسم كما هو
    }
    
    var data = coursesSheet.getDataRange().getValues();
    
    // البحث عن المادة في العمود الأول (افتراضيًا)
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === courseCode.toString().trim()) {
        // إذا كان هناك اسم معروض في العمود الثاني، استخدمه
        if (data[i][1] && data[i][1].toString().trim() !== '') {
          return data[i][1].toString().trim();
        }
        return courseCode;
      }
    }
    
    return courseCode; // إذا لم تُوجد المادة، ارجع الاسم الأصلي
    
  } catch (error) {
    console.error('خطأ في getCourseDisplayName:', error);
    return courseCode;
  }
}

// دالة لجلب قائمة المواد من ورقة المواد1
function getCoursesFromSheet() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var coursesSheet = ss.getSheetByName('المواد1');
    
    if (!coursesSheet) {
      return {
        success: false,
        message: "ورقة المواد1 غير موجودة",
        courses: []
      };
    }
    
    var data = coursesSheet.getDataRange().getValues();
    var courses = [];
    
    // تخطي الصف الأول إذا كان يحتوي على عناوين
    var startRow = 0;
    if (data.length > 0 && (data[0][0] === 'اسم المادة' || data[0][0] === 'كود المادة')) {
      startRow = 1;
    }
    
    for (var i = startRow; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        var course = {
          code: data[i][0].toString().trim(),
          name: data[i][1] ? data[i][1].toString().trim() : data[i][0].toString().trim()
        };
        courses.push(course);
      }
    }
    
    return {
      success: true,
      message: "تم جلب المواد بنجاح",
      courses: courses
    };
    
  } catch (error) {
    console.error('خطأ في getCoursesFromSheet:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب المواد: " + error.message,
      courses: []
    };
  }
}

// دالة مساعدة لحفظ الحضور في الورقة
function saveAttendanceToSheet(attendanceData, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var attendanceSheet = ss.getSheetByName('الحضور');
    
    // إنشاء ورقة الحضور إذا لم تكن موجودة
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
      attendanceSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      console.log('تم إنشاء ورقة الحضور الجديدة');
    }
    
    // إضافة البيانات
    var newData = [];
    var currentDate = new Date().toLocaleDateString('ar-EG');
    var currentTime = new Date().toLocaleTimeString('ar-EG');
    
    attendanceData.forEach(function(record) {
      newData.push([
        currentDate,
        currentTime,
        record.id,
        record.name,
        course,
        classGroup
      ]);
    });
    
    if (newData.length > 0) {
      attendanceSheet.getRange(attendanceSheet.getLastRow() + 1, 1, newData.length, 6).setValues(newData);
      console.log('تم حفظ ' + newData.length + ' سجل حضور');
    }
    
    return { success: true, count: newData.length };
    
  } catch (error) {
    console.error('خطأ في saveAttendanceToSheet:', error);
    return { success: false, message: error.message };
  }
}

// دالة إنشاء ملف Excel
function createAttendanceExcelFile(attendanceData, course, classGroup) {
  try {
    var currentDate = new Date();
    var formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var fileName = 'حضور ' + course + ' - ' + classGroup + ' - ' + formattedDate;
    
    var newSS = SpreadsheetApp.create(fileName);
    var sheet = newSS.getActiveSheet();
    
    // العناوين
    var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // البيانات
    var data = [];
    var currentTime = new Date().toLocaleTimeString('ar-EG');
    
    attendanceData.forEach(function(record) {
      data.push([
        formattedDate,
        currentTime,
        record.id,
        record.name,
        course,
        classGroup
      ]);
    });
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
    // التنسيق
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    sheet.autoResizeColumns(1, headers.length);
    
    // نقل الملف إلى مجلد التقارير
    var file = DriveApp.getFileById(newSS.getId());
    var folder = getOrCreateAttendanceFolder();
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
    
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return { url: file.getUrl(), name: fileName };
    
  } catch (error) {
    console.error('خطأ في createAttendanceExcelFile:', error);
    return { url: '', name: '' };
  }
}

// دالة إنشاء مجلد التقارير
function getOrCreateAttendanceFolder() {
  try {
    var folderName = "تقارير الحضور";
    var folders = DriveApp.getFoldersByName(folderName);
    
    if (folders.hasNext()) {
      return folders.next();
    } else {
      return DriveApp.createFolder(folderName);
    }
  } catch (error) {
    console.error('خطأ في getOrCreateAttendanceFolder:', error);
    throw error;
  }
}

// دالة محسنة لحفظ الحضور في الورقة
function saveAttendanceToSheet(attendanceData, course, classGroup) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var attendanceSheet = ss.getSheetByName('الحضور');
    
    // إنشاء ورقة الحضور إذا لم تكن موجودة
    if (!attendanceSheet) {
      attendanceSheet = ss.insertSheet('الحضور');
      var headers = ['التاريخ', 'الوقت', 'الرقم الجامعي', 'اسم الطالب', 'المادة', 'الفئة'];
      attendanceSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      console.log('تم إنشاء ورقة الحضور الجديدة');
    }
    
    // إضافة البيانات
    var newData = [];
    var currentDate = new Date().toLocaleDateString('ar-EG');
    var currentTime = new Date().toLocaleTimeString('ar-EG');
    
    // التأكد من أن attendanceData هي مصفوفة
    if (!Array.isArray(attendanceData)) {
      console.error('attendanceData ليست مصفوفة:', typeof attendanceData);
      return { success: false, message: "تنسيق البيانات غير صحيح" };
    }
    
    attendanceData.forEach(function(record) {
      newData.push([
        currentDate,
        currentTime,
        record.id,
        record.name,
        course,
        classGroup
      ]);
    });
    
    if (newData.length > 0) {
      attendanceSheet.getRange(attendanceSheet.getLastRow() + 1, 1, newData.length, 6).setValues(newData);
      console.log('تم حفظ ' + newData.length + ' سجل حضور');
    }
    
    return { success: true, count: newData.length };
    
  } catch (error) {
    console.error('خطأ في saveAttendanceToSheet:', error);
    return { success: false, message: error.message };
  }
}

// دالة محسنة لتسجيل الإنذارات التلقائية
function registerAutomaticAbsenceWarnings(classGroup, course, presentStudents) {
  try {
    console.log('بدء تسجيل الإنذارات التلقائية للفئة:', classGroup);
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب جميع الطلاب في الفئة
    var allStudents = getStudentsByClass(classGroup);
    console.log('الطلاب في الفئة ' + classGroup + ': ' + allStudents.length);
    
    // استخراج أرقام الطلاب الحاضرين
    var presentStudentIds = [];
    if (Array.isArray(presentStudents)) {
      presentStudentIds = presentStudents.map(function(student) {
        return student.id ? student.id.toString() : '';
      }).filter(function(id) { return id !== ''; });
    }
    console.log('الطلاب الحاضرين: ' + presentStudentIds.length);
    
    // تحديد الطلاب الغائبين
    var absentStudents = allStudents.filter(function(student) {
      return !presentStudentIds.includes(student.id.toString());
    });
    console.log('الطلاب الغائبين: ' + absentStudents.length);
    
    // تسجيل الإنذارات إذا كان هناك غياب
    if (absentStudents.length > 0) {
      var warningsAdded = addAbsenceWarningsToSheet(absentStudents, course, classGroup);
      console.log('تم تسجيل ' + warningsAdded + ' إنذار غياب');
      
      return {
        absentCount: absentStudents.length,
        message: "تم تسجيل " + absentStudents.length + " إنذار غياب تلقائي",
        absentStudents: absentStudents,
        warningsAdded: warningsAdded
      };
    }
    
    return {
      absentCount: 0,
      message: "لا يوجد غياب - جميع الطلاب حاضرون",
      absentStudents: []
    };
    
  } catch (error) {
    console.error('خطأ في registerAutomaticAbsenceWarnings:', error);
    return {
      absentCount: 0,
      message: "خطأ في تسجيل الإنذارات: " + error.message,
      absentStudents: []
    };
  }
}

// دالة للتحقق من صحة السنة الدراسية
function validateStudentYear(studentId, expectedYear) {
    try {
        if (!expectedYear) return true; // إذا لم يتم تحديد سنة، اقبل جميع الطلاب
        
        var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
        var statusSheet = ss.getSheetByName('الحالة_الدراسية');
        
        if (!statusSheet) return true; // إذا لم توجد ورقة الحالة، اقبل الطالب
        
        var data = statusSheet.getDataRange().getValues();
        
        for (var i = 1; i < data.length; i++) {
            if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
                var studentYear = data[i][2] ? data[i][2].toString().trim() : '';
                return studentYear === expectedYear;
            }
        }
        
        return false; // إذا لم يُعثر على الطالب في سجل الحالة
    } catch (error) {
        console.error('خطأ في validateStudentYear:', error);
        return false;
    }
}
// دالة للتحقق من تنسيق ورقة الحالة_الدراسية
function debugStatusSheet() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return {
        success: false,
        message: "❌ ورقة الحالة_الدراسية غير موجودة"
      };
    }
    
    var data = statusSheet.getDataRange().getValues();
    var headers = data[0];
    var sampleData = data.slice(1, 6); // أول 5 صفوف بعد العناوين
    
    return {
      success: true,
      message: "✅ تم العثور على ورقة الحالة_الدراسية",
      headers: headers,
      sampleData: sampleData,
      totalRows: data.length
    };
    
  } catch (error) {
    return {
      success: false,
      message: "❌ خطأ في فحص الورقة: " + error.message
    };
  }
}
// دالة تشخيص البوابة
function debugSystem() {
    showLoading(true);
    
    google.script.run.withSuccessHandler(function(result) {
        showLoading(false);
        
        if (result.success) {
            let debugInfo = `
                <h4>🔧 تقرير تشخيص البوابة</h4>
                <div style="text-align: right; direction: rtl;">
                    <p><strong>✅ حالة الورقة:</strong> ${result.message}</p>
                    <p><strong>📊 عدد الصفوف:</strong> ${result.totalRows}</p>
                    <p><strong>🏷️ العناوين:</strong> ${result.headers.join(' | ')}</p>
                    <hr>
                    <p><strong>📋 عينة من البيانات:</strong></p>
            `;
            
            result.sampleData.forEach((row, index) => {
                debugInfo += `<p><strong>الصف ${index + 1}:</strong> ${row.join(' | ')}</p>`;
            });
            
            debugInfo += `</div>`;
            
            showAlert(debugInfo, 'info');
        } else {
            showAlert('❌ ' + result.message, 'error');
        }
    }).withFailureHandler(function(error) {
        showLoading(false);
        showAlert('❌ خطأ في التشخيص: ' + error.message, 'error');
    }).debugStatusSheet();
}
// دالة لفحص تنسيق ورقة الحالة_الدراسية
function debugStudentStatus(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return {
        success: false,
        message: "❌ ورقة الحالة_الدراسية غير موجودة"
      };
    }
    
    const data = statusSheet.getDataRange().getValues();
    const headers = data[0];
    
    // البحث عن الطالب
    let studentData = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
        studentData = {
          row: i + 1,
          data: data[i],
          headers: headers
        };
        break;
      }
    }
    
    return {
      success: true,
      message: "✅ تم فحص الورقة",
      headers: headers,
      studentData: studentData,
      totalRows: data.length,
      sample: data.slice(0, 5) // أول 5 صفوف
    };
    
  } catch (error) {
    return {
      success: false,
      message: "❌ خطأ في الفحص: " + error.message
    };
  }
} 
// دالة لفحص ورقة إعدادات الفئات الأولى
function debugFirstYearSettings() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const settingsSheet = ss.getSheetByName('إعدادات_الفئات_الأولى');
    
    if (!settingsSheet) {
      return {
        success: false,
        message: "❌ ورقة إعدادات_الفئات_الأولى غير موجودة"
      };
    }
    
    const data = settingsSheet.getDataRange().getValues();
    const headers = data[0];
    
    return {
      success: true,
      message: "✅ تم فحص ورقة الإعدادات",
      headers: headers,
      data: data,
      totalRows: data.length
    };
    
  } catch (error) {
    return {
      success: false,
      message: "❌ خطأ في الفحص: " + error.message
    };
  }
}

// دالة لفحص حالة الطالب والفئات
function debugStudentClasses(studentId) {
  try {
    console.log('🐛 بدء تصحيح حالة الفئات للطالب:', studentId);
    
    const year = getStudentYear(studentId);
    console.log('📅 سنة الطالب:', year);
    
    const availableClasses = getAvailableClasses(studentId);
    console.log('🎯 الفئات المتاحة:', availableClasses);
    
    const classSettings = getClassSettings(year);
    console.log('⚙️ إعدادات الفئات:', classSettings);
    
    const classCounts = getClassCounts(year);
    console.log('👥 أعداد الطلاب:', classCounts);
    
    return {
      success: true,
      studentYear: year,
      availableClasses: availableClasses,
      classSettings: classSettings,
      classCounts: classCounts
    };
    
  } catch (error) {
    console.error('❌ خطأ في التصحيح:', error);
    return {
      success: false,
      error: error.message
    };
  }
}
// دالة لفحص حالة الطالب والفئات المتاحة
function debugStudentClassSystem(studentId) {
  try {
    console.log('🔍 بدء فحص بوابة الفئات للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // 1. التحقق من وجود الطالب
    const mainSheet = ss.getSheetByName('الطلاب');
    const mainData = mainSheet.getDataRange().getValues();
    let studentFound = false;
    let studentInfo = {};
    
    for (let i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId) {
        studentFound = true;
        studentInfo = {
          name: mainData[i][2] || '',
          currentClass: mainData[i][10] || '',
          yearMajor: mainData[i][3] || ''
        };
        break;
      }
    }
    
    if (!studentFound) {
      return { success: false, message: 'الطالب غير موجود' };
    }
    
    // 2. جلب سنة الطالب
    const studentYear = getStudentYear(studentId);
    
    // 3. جلب إعدادات الفئات
    const classSettings = getClassSettings(studentYear);
    
    // 4. جلب أعداد الطلاب الحالية
    const classCounts = getClassCounts(studentYear);
    
    // 5. حساب الفئات المتاحة
    const availableClasses = [];
    for (const className in classSettings) {
      const maxCapacity = classSettings[className];
      const currentCount = classCounts[className] || 0;
      const availableSlots = maxCapacity - currentCount;
      
      availableClasses.push({
        name: className,
        maxCapacity: maxCapacity,
        currentCount: currentCount,
        availableSlots: availableSlots,
        isAvailable: availableSlots > 0
      });
    }
    
    return {
      success: true,
      studentInfo: studentInfo,
      studentYear: studentYear,
      classSettings: classSettings,
      classCounts: classCounts,
      availableClasses: availableClasses,
      debugInfo: {
        mainDataLength: mainData.length,
        studentFound: studentFound,
        settingsSheetExists: !!ss.getSheetByName('إعدادات_الفئات_الأولى') || !!ss.getSheetByName('إعدادات_الفئات'),
        statusSheetExists: !!ss.getSheetByName('الحالة_الدراسية')
      }
    };
    
  } catch (error) {
    console.error('Error in debugStudentClassSystem:', error);
    return { success: false, error: error.message };
  }
}
// دالة لفحص هيكل ورقة الحالة_الدراسية بالتفصيل
function debugStatusSheetStructure() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return { success: false, message: '❌ ورقة الحالة_الدراسية غير موجودة' };
    }
    
    const data = statusSheet.getDataRange().getValues();
    const headers = data[0];
    
    // عرض كل العمود والعناوين
    const structure = [];
    for (let i = 0; i < headers.length; i++) {
      structure.push({
        column: i + 1,
        header: headers[i] || '(فارغ)',
        letter: String.fromCharCode(65 + i) // A, B, C, ...
      });
    }
    
    // عرض أول 5 صفوف من البيانات
    const sampleRows = [];
    for (let i = 1; i < Math.min(data.length, 6); i++) {
      const rowData = {};
      for (let j = 0; j < headers.length; j++) {
        rowData[headers[j] || `العمود ${j+1}`] = data[i][j] || '(فارغ)';
      }
      sampleRows.push(rowData);
    }
    
    return {
      success: true,
      structure: structure,
      sampleRows: sampleRows,
      totalRows: data.length,
      message: `📊 هيكل الورقة: ${headers.length} أعمدة، ${data.length} صفوف`
    };
    
  } catch (error) {
    return { success: false, error: error.message };
  }
}
// دالة محسنة لاكتشاف السنة من العمود C
function detectStudentYear(studentId) {
  try {
    console.log('🔍 البحث عن سنة الطالب في الحالة_الدراسية:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      console.log('⚠️ ورقة الحالة_الدراسية غير موجودة');
      return determineDefaultYear(studentId);
    }
    
    const data = statusSheet.getDataRange().getValues();
    console.log('📊 عدد صفوف الحالة_الدراسية:', data.length);
    
    // البحث عن الطالب في العمود A (الرقم الجامعي)
    for (let i = 1; i < data.length; i++) {
      const rowStudentId = data[i][0] ? data[i][0].toString().trim() : '';
      
      if (rowStudentId === studentId.toString().trim()) {
        console.log('✅ وجدت الطالب في الصف:', i + 1);
        console.log('📋 بيانات الصف:', data[i]);
        
        // البحث عن السنة في العمود C (المؤشر 2)
        if (data[i][2] && data[i][2].toString().trim() !== '') {
          const year = data[i][2].toString().trim();
          console.log('🎯 السنة من العمود C:', year);
          return year;
        }
        
        // إذا كان العمود C فارغاً، ابحث في الأعمدة الأخرى
        for (let j = 0; j < data[i].length; j++) {
          if (j !== 2 && data[i][j] && data[i][j].toString().trim() !== '') {
            const value = data[i][j].toString().trim();
            if (value.includes('أولى') || value.includes('ثانية') || value.includes('سنة')) {
              console.log('🔍 السنة من العمود', j + 1, ':', value);
              return value;
            }
          }
        }
        
        console.log('⚠️ الطالب موجود لكن السنة غير محددة');
        return determineDefaultYear(studentId);
      }
    }
    
    console.log('❌ الطالب غير موجود في الحالة_الدراسية');
    return determineDefaultYear(studentId);
    
  } catch (error) {
    console.error('❌ خطأ في detectStudentYear:', error);
    return determineDefaultYear(studentId);
  }
}

// دالة تشخيص مفصلة لمشكلة السنة
function debugStudentYearIssue(studentId) {
  try {
    console.log('🐛 تشخيص مشكلة السنة للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return {
        success: false,
        message: '❌ ورقة الحالة_الدراسية غير موجودة'
      };
    }
    
    const data = statusSheet.getDataRange().getValues();
    const headers = data[0];
    
    // البحث عن الطالب
    let studentRow = -1;
    let studentData = null;
    
    for (let i = 1; i < data.length; i++) {
      const rowStudentId = data[i][0] ? data[i][0].toString().trim() : '';
      if (rowStudentId === studentId.toString().trim()) {
        studentRow = i + 1;
        studentData = data[i];
        break;
      }
    }
    
    if (studentRow === -1) {
      return {
        success: false,
        message: '❌ الطالب غير موجود في الحالة_الدراسية'
      };
    }
    
    // تحليل البيانات
    const analysis = {
      studentId: studentId,
      studentRow: studentRow,
      headers: headers,
      studentData: studentData,
      yearFromColumnC: studentData[2] ? studentData[2].toString().trim() : 'فارغ',
      allColumns: []
    };
    
    // جمع بيانات جميع الأعمدة
    for (let i = 0; i < headers.length; i++) {
      analysis.allColumns.push({
        column: i + 1,
        header: headers[i] || `العمود ${i+1}`,
        value: studentData[i] ? studentData[i].toString().trim() : 'فارغ',
        letter: String.fromCharCode(65 + i)
      });
    }
    
    return {
      success: true,
      analysis: analysis,
      message: `✅ تم تحليل بيانات الطالب - السنة في العمود C: "${analysis.yearFromColumnC}"`
    };
    
  } catch (error) {
    return {
      success: false,
      error: error.message
    };
  }
}
// دالة محسنة ومضمونة لجلب سنة الطالب
function getStudentYear(studentId) {
  try {
    console.log('🎯 بدء جلب سنة الطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      console.log('⚠️ ورقة الحالة_الدراسية غير موجودة');
      return 'سنة أولى'; // قيمة افتراضية
    }
    
    const data = statusSheet.getDataRange().getValues();
    console.log('📊 عدد صفوف الحالة_الدراسية:', data.length);
    
    // البحث عن الطالب في جميع الصفوف
    for (let i = 1; i < data.length; i++) {
      const rowStudentId = data[i][0] ? data[i][0].toString().trim() : '';
      
      if (rowStudentId === studentId.toString().trim()) {
        console.log('✅ وجدت الطالب في الصف:', i + 1);
        console.log('📋 بيانات الصف كاملة:', data[i]);
        
        // السنة في العمود C (المؤشر 2)
        if (data[i][2] !== undefined && data[i][2] !== null && data[i][2].toString().trim() !== '') {
          const year = data[i][2].toString().trim();
          console.log('🎯 السنة من العمود C:', year);
          return cleanYearFormat(year);
        }
        
        console.log('⚠️ الطالب موجود لكن السنة غير محددة في العمود C');
        return 'سنة أولى';
      }
    }
    
    console.log('❌ الطالب غير موجود في الحالة_الدراسية');
    return 'سنة أولى';
    
  } catch (error) {
    console.error('❌ خطأ في getStudentYear:', error);
    return 'سنة أولى';
  }
}

// دالة مساعدة لتنظيف تنسيق السنة
function cleanYearFormat(year) {
  if (!year || year === 'undefined' || year === 'null' || year === 'غير محدد') {
    return 'سنة أولى';
  }
  
  const cleanYear = year.toString().trim();
  
  // توحيد التنسيق
  if (cleanYear.includes('أولى') || cleanYear === '1' || cleanYear === 'الأولى') {
    return 'سنة أولى';
  } else if (cleanYear.includes('ثانية') || cleanYear === '2' || cleanYear === 'الثانية') {
    return 'سنة ثانية';
  } else if (cleanYear.includes('ثالثة') || cleanYear === '3' || cleanYear === 'الثالثة') {
    return 'سنة ثالثة';
  }
  
  return cleanYear;
}
// دالة محسنة لجلب إعدادات الفئات حسب السنة
function getClassSettings(studentYear) {
  try {
    console.log('⚙️ جلب إعدادات الفئات للسنة:', studentYear);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // تحديد اسم الورقة حسب السنة
    let sheetName;
    if (studentYear.includes('أولى')) {
      sheetName = 'إعدادات_الفئات_الأولى';
      console.log('📋 استخدام إعدادات السنة الأولى');
    } else {
      sheetName = 'إعدادات_الفئات';
      console.log('📋 استخدام إعدادات السنة الثانية');
    }
    
    let sheet = ss.getSheetByName(sheetName);
    
    // إذا لم توجد الورقة المخصصة، استخدم الإعدادات الافتراضية
    if (!sheet) {
      console.log('⚠️ الورقة غير موجودة:', sheetName);
      return getDefaultClassSettings(studentYear);
    }
    
    const data = sheet.getDataRange().getValues();
    const settings = {};
    
    // افترض أن العمود A للفئة والعمود B للسعة
    for (let i = 1; i < data.length; i++) {
      const className = data[i][0] ? data[i][0].toString().trim() : '';
      const capacity = data[i][1] ? parseInt(data[i][1]) : 0;
      
      if (className && className !== '' && !isNaN(capacity)) {
        settings[className] = capacity;
        console.log('🔧 إعدادات الفئة:', className, '->', capacity);
      }
    }
    
    // إذا لم نجد بيانات، استخدم الإعدادات الافتراضية
    if (Object.keys(settings).length === 0) {
      console.log('⚠️ لا توجد بيانات في الورقة، استخدام الإعدادات الافتراضية');
      return getDefaultClassSettings(studentYear);
    }
    
    console.log('✅ الإعدادات النهائية:', settings);
    return settings;
    
  } catch (error) {
    console.error('❌ Error in getClassSettings:', error);
    return getDefaultClassSettings(studentYear);
  }
}

// دالة للإعدادات الافتراضية
function getDefaultClassSettings(studentYear) {
  if (studentYear.includes('أولى')) {
    // إعدادات افتراضية للسنة الأولى
    return {
      'أ': 100, 'ب': 100, 'ج': 100,
    };
  } else {
    // إعدادات افتراضية للسنة الثانية
    return {
      'أ': 25, 'ب': 25, 'ج': 25, 'د': 25,
      'ه': 25, 'و': 25, 'ز': 25, 'ح': 25
    };
  }
}
// دالة محسنة لجلب عدد الطلاب في كل فئة حسب السنة
function getClassCounts(studentYear) {
  try {
    console.log('👥 جلب أعداد الطلاب للسنة:', studentYear);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!mainSheet) {
      console.error('❌ ورقة الطلاب غير موجودة!');
      return getEmptyClassCounts();
    }
    
    const mainData = mainSheet.getDataRange().getValues();
    
    // جلب بيانات الحالة الدراسية لتصفية الطلاب حسب السنة
    let statusData = [];
    if (statusSheet) {
      statusData = statusSheet.getDataRange().getValues();
    }
    
    const counts = {};
    
    // تهيئة جميع الفئات المحتملة
    const allClasses = ['أ', 'ب', 'ج', 'د'];
    allClasses.forEach(className => {
      counts[className] = 0;
    });
    
    let totalStudents = 0;
    let filteredStudents = 0;
    
    for (let i = 1; i < mainData.length; i++) {
      const studentId = mainData[i][0] ? mainData[i][0].toString().trim() : '';
      const studentClass = mainData[i][10] ? mainData[i][10].toString().trim() : '';
      
      if (studentId && studentClass && counts.hasOwnProperty(studentClass)) {
        totalStudents++;
        
        // التحقق من سنة الطالب
        const studentYearFromStatus = getStudentYearFromStatus(studentId, statusData);
        
        // إذا كانت السنة تتطابق أو لم يتم تحديد سنة (للتوافق)
        if (!studentYear || studentYearFromStatus.includes(studentYear) || studentYear.includes(studentYearFromStatus)) {
          counts[studentClass]++;
          filteredStudents++;
        }
      }
    }
    
    console.log('📊 إحصائيات الأعداد:', {
      إجمالي_الطلاب: totalStudents,
      الطلاب_بعد_التصفية: filteredStudents,
      الأعداد_النهائية: counts
    });
    
    return counts;
    
  } catch (error) {
    console.error('❌ Error in getClassCounts:', error);
    return getEmptyClassCounts();
  }
}

// دالة للعدادات الفارغة
function getEmptyClassCounts() {
  return {
    'أ': 0, 'ب': 0, 'ج': 0, 'د': 0,
    'ه': 0, 'و': 0, 'ز': 0, 'ح': 0
  };
}
// الدالة الرئيسية المحسنة لجلب الفئات المتاحة
function getAvailableClasses(studentId) {
  try {
    console.log('🎯 جلب الفئات المتاحة للطالب:', studentId);
    
    // جلب سنة الطالب
    const studentYear = getStudentYear(studentId);
    console.log('📅 سنة الطالب:', studentYear);
    
    // جلب إعدادات الفئات المناسبة للسنة
    const classSettings = getClassSettings(studentYear);
    console.log('⚙️ إعدادات الفئات:', classSettings);
    
    // جلب أعداد الطلاب الحالية لنفس السنة
    const classCounts = getClassCounts(studentYear);
    console.log('👥 أعداد الطلاب:', classCounts);
    
    // حساب الفئات المتاحة
    const availableClasses = [];
    
    for (const className in classSettings) {
      const maxCapacity = classSettings[className];
      const currentCount = classCounts[className] || 0;
      const availableSlots = maxCapacity - currentCount;
      
      availableClasses.push({
        name: className,
        displayText: `الفئة ${className} (${currentCount}/${maxCapacity}) - ${availableSlots} مقعد متبقي - ${studentYear}`,
        maxCapacity: maxCapacity,
        currentCount: currentCount,
        availableSlots: availableSlots,
        isAvailable: availableSlots > 0,
        studentYear: studentYear
      });
    }
    
    console.log('✅ الفئات المتاحة:', availableClasses);
    return availableClasses;
    
  } catch (error) {
    console.error('❌ Error in getAvailableClasses:', error);
    // في حالة الخطأ، إرجاع قائمة افتراضية
    return getDefaultAvailableClasses();
  }
}

// دالة للفئات الافتراضية في حالة الخطأ
function getDefaultAvailableClasses() {
  return [
    { name: 'أ', displayText: 'الفئة أ (0/30) - 30 مقعد متبقي - سنة أولى', isAvailable: true },
    { name: 'ب', displayText: 'الفئة ب (0/30) - 30 مقعد متبقي - سنة أولى', isAvailable: true },
    { name: 'ج', displayText: 'الفئة ج (0/30) - 30 مقعد متبقي - سنة أولى', isAvailable: true },
  ];
}
// دالة محسنة لتغيير فئة الطالب
function changeStudentClass(e) {
  try {
    console.log('🔄 بدء تغيير الفئة:', e);
    
    // استخراج المعلمات بشكل آمن
    let studentId, password, newClass;
    
    if (e.parameter) {
      studentId = e.parameter.studentId || e.parameter['studentId'];
      password = e.parameter.password || e.parameter['password'];
      newClass = e.parameter.newClass || e.parameter['newClass'];
    } else {
      studentId = e.studentId;
      password = e.password;
      newClass = e.newClass;
    }
    
    console.log('📝 المدخلات:', { studentId, newClass });
    
    if (!studentId || !password || !newClass) {
      return {
        success: false,
        message: "❌ جميع الحقول مطلوبة"
      };
    }
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    let studentFound = false;
    let rowIndex = -1;
    let currentClass = '';
    let lastChangeDate = '';
    let studentName = '';
    
    // البحث عن الطالب والتحقق من كلمة السر
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == studentId && data[i][1] == password) {
        studentFound = true;
        rowIndex = i;
        currentClass = data[i][10] || '';
        lastChangeDate = data[i][11] || '';
        studentName = data[i][2] || '';
        break;
      }
    }
    
    if (!studentFound) {
      return {
        success: false,
        message: "❌ الرقم الجامعي أو كلمة السر غير صحيحة"
      };
    }
    
    // جلب سنة الطالب
    const studentYear = getStudentYear(studentId);
    console.log('📅 سنة الطالب:', studentYear);
    
    // التحقق إذا كانت الفئة الجديدة هي نفس الفئة الحالية
    if (currentClass === newClass) {
      return {
        success: false,
        message: `❌ أنت مسجل بالفعل في الفئة ${newClass}`
      };
    }
    
    // التحقق من الوقت المنقضي منذ آخر تغيير (ساعة على الأقل)
    if (lastChangeDate) {
      const lastChange = new Date(lastChangeDate);
      const now = new Date();
      const diffInHours = (now - lastChange) / (1000 * 60 * 60);
      
      if (diffInHours < 1) {
        const remainingMinutes = Math.ceil(60 - (diffInHours * 60));
        return {
          success: false,
          message: `⏳ يمكنك تغيير الفئة مرة أخرى بعد ${remainingMinutes} دقيقة`
        };
      }
    }
    
    // التحقق من سعة الفئة الجديدة حسب السنة الدراسية
    const classSettings = getClassSettings(studentYear);
    const classCounts = getClassCounts(studentYear);
    
    if (!classSettings.hasOwnProperty(newClass)) {
      return {
        success: false,
        message: "❌ الفئة المحددة غير صحيحة"
      };
    }
    
    const maxCapacity = classSettings[newClass];
    const currentCount = classCounts[newClass] || 0;
    
    if (currentCount >= maxCapacity) {
      return {
        success: false,
        message: `❌ الفئة ${newClass} ممتلئة (${currentCount}/${maxCapacity}) - السنة: ${studentYear}`
      };
    }
    
    // تحديث الفئة وتاريخ التغيير
    mainSheet.getRange(rowIndex + 1, 11).setValue(newClass); // العمود K (الفئة)
    mainSheet.getRange(rowIndex + 1, 12).setValue(new Date()); // العمود L (تاريخ آخر تغيير)
    
    // تسجيل التغيير في السجل
    const scriptProperties = PropertiesService.getScriptProperties();
    const currentUser = scriptProperties.getProperty('current_user') || 'الطالب';
    
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      'تغيير الفئة',
      studentId,
      studentName,
      `تم تغيير الفئة من ${currentClass} إلى ${newClass} - السنة: ${studentYear}`,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    console.log('✅ تم تغيير الفئة بنجاح:', {
      الطالب: studentName,
      من: currentClass,
      إلى: newClass,
      السنة: studentYear
    });
    
    return {
      success: true,
      message: `✅ تم تغيير الفئة بنجاح إلى ${newClass} - السنة: ${studentYear}`,
      newClass: newClass,
      studentYear: studentYear,
      studentName: studentName
    };
    
  } catch (error) {
    console.error('❌ Error in changeStudentClass:', error);
    return {
      success: false,
      message: "❌ حدث خطأ أثناء تغيير الفئة: " + error.message
    };
  }
}
// دالة لعرض برنامج طلاب السنة الأولى
function showFirstYearSchedule() {
  try {
    var template = HtmlService.createTemplateFromFile('first-year-schedule');
    return template.evaluate()
      .setTitle('برنامج السنة الأولى - بوابة الطالب')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    console.error('Error in showFirstYearSchedule:', error);
    return showMessage('حدث خطأ في تحميل برنامج السنة الأولى');
  }
}

// دالة لجلب برنامج السنة الأولى من ورقة برنامج_أولى
function getFirstYearSchedule() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب برنامج السنة الأولى من ورقة برنامج_أولى
    var scheduleSheet = ss.getSheetByName('برنامج_أولى');
    
    if (!scheduleSheet) {
      return {
        success: false,
        message: "❌ ورقة برنامج_أولى غير موجودة"
      };
    }
    
    var scheduleData = scheduleSheet.getDataRange().getValues();
    
    // إذا كانت الورقة فارغة، إنشاء برنامج افتراضي
    if (scheduleData.length <= 1) {
      createDefaultFirstYearSchedule(scheduleSheet);
      scheduleData = scheduleSheet.getDataRange().getValues();
    }
    
    var headers = scheduleData[0];
    var scheduleRows = scheduleData.slice(1);
    
    // تحويل البيانات إلى تنسيق مناسب
    var schedule = processFirstYearSchedule(headers, scheduleRows);
    
    return {
      success: true,
      message: "✅ تم تحميل برنامج السنة الأولى بنجاح",
      schedule: schedule,
      headers: headers,
      rawData: scheduleRows
    };
    
  } catch (error) {
    console.error('Error in getFirstYearSchedule:', error);
    return {
      success: false,
      message: "❌ حدث خطأ: " + error.message
    };
  }
}

// دالة لمعالجة برنامج السنة الأولى
function processFirstYearSchedule(headers, rows) {
  var schedule = {};
  var days = ['الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس'];
  
  // تهيئة الأيام
  days.forEach(function(day) {
    schedule[day.toLowerCase()] = [];
  });
  
  // معالجة كل صف في البيانات
  rows.forEach(function(row) {
    if (row[0] && row[0].toString().trim() !== '') {
      var timeSlot = row[0].toString().trim(); // الوقت من العمود الأول
      
      // معالجة كل يوم (الأعمدة 1-5)
      for (var i = 0; i < days.length; i++) {
        var day = days[i].toLowerCase();
        var subject = row[i + 1] ? row[i + 1].toString().trim() : '';
        
        if (subject && subject !== '') {
          schedule[day].push({
            time: timeSlot,
            subject: subject,
            day: days[i]
          });
        }
      }
    }
  });
  
  return schedule;
}

// دالة لإنشاء برنامج افتراضي للسنة الأولى
function createDefaultFirstYearSchedule(sheet) {
  // مسح البيانات الحالية
  sheet.clear();
  
  // إنشاء العناوين
  var headers = ['الوقت', 'الأحد', 'الإثنين', 'الثلاثاء', 'الأربعاء', 'الخميس'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // البيانات الافتراضية لبرنامج السنة الأولى
  var defaultSchedule = [
    ['08:00 - 09:00', 'تشريح الأسنان', 'علم الأدوية', 'تشريح الأسنان', 'مواد وقائية', 'إجازة'],
    ['09:00 - 10:00', 'تشريح الأسنان', 'علم الأدوية', 'تشريح الأسنان', 'مواد وقائية', 'إجازة'],
    ['10:00 - 11:00', 'محاضرة عامة', 'عملي أدوية', 'محاضرة تثقيفية', 'عملي مواد', 'إجازة'],
    ['11:00 - 12:00', 'محاضرة عامة', 'عملي أدوية', 'محاضرة تثقيفية', 'عملي مواد', 'إجازة'],
    ['12:00 - 01:00', 'راحة', 'راحة', 'راحة', 'راحة', 'إجازة'],
    ['01:00 - 02:00', 'ندوة طبية', '---', '---', '---', 'إجازة']
  ];
  
  // إضافة البيانات الافتراضية
  sheet.getRange(2, 1, defaultSchedule.length, defaultSchedule[0].length)
    .setValues(defaultSchedule);
  
  // تنسيق الورقة
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#4CAF50')
    .setFontColor('white')
    .setFontWeight('bold');
  
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
  
  console.log('تم إنشاء برنامج السنة الأولى الافتراضي');
}

// دالة محسنة لجلب جدول الدوام حسب السنة الدراسية
function getWeeklySchedule(studentId) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب سنة الطالب من ورقة الحالة_الدراسية
    var studentYear = getStudentYear(studentId);
    console.log('سنة الطالب:', studentYear);
    
    // تحديد الورقة المناسبة حسب السنة
    var scheduleSheet;
    if (studentYear.includes('أولى')) {
      scheduleSheet = ss.getSheetByName('برنامج_أولى');
      console.log('استخدام برنامج السنة الأولى');
    } else {
      scheduleSheet = ss.getSheetByName('برنامج_الدوام');
      console.log('استخدام برنامج السنة الثانية');
    }
    
    // إذا لم توجد الورقة المخصصة، استخدم الافتراضية
    if (!scheduleSheet) {
      console.log('الورقة المخصصة غير موجودة، استخدام برنامج_الدوام');
      scheduleSheet = ss.getSheetByName('برنامج_الدوام');
    }
    
    // إذا ما في ورقة الدوام، ننشئها بالتنسيق الجديد
    if (!scheduleSheet) {
      scheduleSheet = createAdvancedScheduleSheet(ss, studentYear);
    }
    
    // جلب بيانات جدول الدوام
    var scheduleData = scheduleSheet.getDataRange().getValues();
    
    // إذا الجدول فاضي، نملأه ببيانات افتراضية
    if (scheduleData.length <= 1) {
      fillAdvancedScheduleData(scheduleSheet, studentYear);
      scheduleData = scheduleSheet.getDataRange().getValues();
    }
    
    // جلب فئة الطالب
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var studentClass = 'أ'; // قيمة افتراضية
    
    for (var i = 0; i < mainData.length; i++) {
      if (mainData[i][0] == studentId) {
        studentClass = mainData[i][10] || 'أ';
        break;
      }
    }
    
    var studentSchedule = null;
    
    // البحث عن الصف الخاص بفئة الطالب
    for (var i = 1; i < scheduleData.length; i++) {
      if (scheduleData[i][0] && scheduleData[i][0].toString().trim() === studentClass.toString().trim()) {
        studentSchedule = scheduleData[i];
        break;
      }
    }
    
    // إذا ما في جدول للفئة، نرجع جدول افتراضي
    if (!studentSchedule) {
      studentSchedule = createAdvancedDefaultScheduleForClass(studentClass, studentYear);
    }
    
    // استخراج المحاضرات لكل يوم (التنسيق الجديد)
    var schedule = extractDailySchedule(scheduleData[0], studentSchedule);
    schedule.class = studentClass;
    schedule.year = studentYear;
    
    return {
      success: true,
      schedule: schedule,
      message: "✅ تم تحميل جدول الدوام بنجاح - السنة: " + studentYear
    };
    
  } catch (error) {
    console.error("Error in getWeeklySchedule:", error);
    return {
      success: false,
      message: "❌ حدث خطأ: " + error.message
    };
  }
}
// دالة لعرض مؤشر التحميل في أي عنصر
// ملاحظة: دوال عرض التحميل الخاصة بالـ DOM أزيلت من سكربت الخادم.
// ضع واجهات المستخدم (DOM manipulation) داخل ملفات HTML/JS للواجهة فقط.
// دالة محسنة لجلب الطلاب حسب الفئة مع تحسين الأداء
function getStudentsByClass(classGroup, yearFilter = '') {
  try {
    console.log('🔍 جاري جلب الطلاب للفئة:', classGroup, 'والسنة:', yearFilter);
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      console.error('❌ ورقة الطلاب غير موجودة!');
      return [];
    }
    
    // استخدام getDisplayValues بدلاً من getValues لتسريع العملية
    var data = mainSheet.getDataRange().getDisplayValues();
    var students = [];
    
    console.log('📊 إجمالي الطلاب في الورقة:', data.length - 1);
    
    // جلب بيانات الحالة الدراسية مرة واحدة فقط
    var statusData = [];
    try {
      var statusSheet = ss.getSheetByName('الحالة_الدراسية');
      if (statusSheet) {
        statusData = statusSheet.getDataRange().getDisplayValues();
      }
    } catch (statusError) {
      console.warn('⚠️ خطأ في تحميل الحالة الدراسية:', statusError);
    }
    
    // استخدام حلقة واحدة فقط
    for (var i = 1; i < data.length; i++) {
      var studentId = data[i][0] ? data[i][0].toString().trim() : '';
      var studentClass = data[i][10] ? data[i][10].toString().trim() : '';
      
      if (studentId && studentClass === classGroup) {
        var firstName = data[i][2] || '';
        var fatherName = data[i][3] || '';
        var lastName = data[i][4] || '';
        
        var fullName = firstName;
        if (fatherName) fullName += ' ' + fatherName;
        if (lastName) fullName += ' ' + lastName;
        
        // جلب السنة الدراسية
        var studentYear = getStudentYearFromStatus(studentId, statusData);
        
        // تطبيق فلتر السنة إذا كان موجوداً
        if (!yearFilter || studentYear.includes(yearFilter)) {
          students.push({
            id: studentId,
            name: fullName.trim() || 'غير معروف',
            email: data[i][9] || '',
            year: studentYear,
            class: studentClass
          });
        }
      }
    }
    
    console.log('✅ النتائج:', {
      الفئة: classGroup,
      السنة: yearFilter,
      'الطلاب المرتجعين': students.length
    });
    
    return students;
    
  } catch (error) {
    console.error('❌ خطأ في getStudentsByClass:', error);
    return [];
  }
}

// دالة مساعدة محسنة لجلب سنة الطالب
function getStudentYearFromStatus(studentId, statusData) {
  try {
    if (!statusData || statusData.length <= 1) {
      return 'سنة أولى';
    }
    
    // استخدام خريطة لتسريع البحث
    for (let i = 1; i < statusData.length; i++) {
      const rowStudentId = statusData[i][0] ? statusData[i][0].toString().trim() : '';
      if (rowStudentId === studentId.toString().trim()) {
        return statusData[i][2] ? statusData[i][2].toString().trim() : 'سنة أولى';
      }
    }
    
    return 'سنة أولى';
  } catch (error) {
    console.error('Error in getStudentYearFromStatus:', error);
    return 'سنة أولى';
  }
}
// إضافة تخزين مؤقت للطلاب
var cache = CacheService.getScriptCache();

function getStudentsByClassWithCache(classGroup, yearFilter = '') {
  var cacheKey = 'students_' + classGroup + '_' + (yearFilter || 'all');
  var cachedData = cache.get(cacheKey);
  
  if (cachedData != null) {
    console.log('📦 استخدام البيانات المخزنة مؤقتاً');
    return JSON.parse(cachedData);
  }
  
  // جلب البيانات الجديدة
  var students = getStudentsByClass(classGroup, yearFilter);
  
  // تخزين في الكاش لمدة 5 دقائق
  if (students.length > 0) {
    cache.put(cacheKey, JSON.stringify(students), 300); // 300 ثانية = 5 دقائق
  }
  
  return students;
}

// تحديث الكاش عند إضافة طالب جديد
function clearStudentsCache() {
  var cache = CacheService.getScriptCache();
  cache.removeAll(['students_a', 'students_b', 'students_c', 'students_all']);
}
// دوال بوابة الاختبارات الإلكترونية


// جلب الاختبارات المتاحة للطالب
function getAvailableExams(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet) {
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentData(studentId);
    const studentClass = studentData.studentClass || 'أ';
    const studentYear = getStudentYear(studentId);
    
    // جلب جميع الاختبارات النشطة
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    // فهارس الأعمدة
    const idIndex = headers.indexOf('معرف_الاختبار') || 0;
    const nameIndex = headers.indexOf('اسم_الاختبار') || 1;
    const subjectIndex = headers.indexOf('المادة') || 2;
    const classIndex = headers.indexOf('الفئة_المستهدفة') || 3;
    const durationIndex = headers.indexOf('المدة') || 4;
    const scoreIndex = headers.indexOf('الدرجة_النهائية') || 5;
    const startIndex = headers.indexOf('تاريخ_البدء') || 6;
    const endIndex = headers.indexOf('تاريخ_الانتهاء') || 7;
    const statusIndex = headers.indexOf('الحالة') || 9;
    
    const now = new Date();
    const availableExams = [];
    
    // جلب نتائج الطالب السابقة
    let previousResults = [];
    if (resultsSheet) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = resultHeaders.indexOf('الرقم_الجامعي') || 1;
      const examIdIndex = resultHeaders.indexOf('معرف_الاختبار') || 2;
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          previousResults.push(resultsData[i][examIdIndex]);
        }
      }
    }
    
    // تصفية الاختبارات المتاحة
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[idIndex];
      const examClass = exam[classIndex];
      const startDate = new Date(exam[startIndex]);
      const endDate = new Date(exam[endIndex]);
      const status = exam[statusIndex];
      
      // التحقق من:
      // 1. أن الاختبار نشط
      // 2. أن الوقت الحالي بين تاريخ البدء والانتهاء
      // 3. أن الفئة المستهدفة تتطابق مع فئة الطالب أو "all"
      // 4. أن الطالب لم يجرِ الاختبار من قبل
      if (status === 'active' && 
          now >= startDate && 
          now <= endDate && 
          (examClass === 'all' || examClass === studentClass) &&
          !previousResults.includes(examId)) {
        
        // جلب عدد الأسئلة
        const questionsCount = getExamQuestionsCount(examId);
        
        availableExams.push({
          id: examId,
          name: exam[nameIndex],
          subject: exam[subjectIndex],
          targetClass: examClass,
          duration: exam[durationIndex],
          totalScore: exam[scoreIndex],
          questionsCount: questionsCount,
          status: 'available'
        });
      }
    }
    
    // إضافة الاختبارات التي أجراها الطالب مسبقاً
    if (resultsSheet) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = resultHeaders.indexOf('الرقم_الجامعي') || 1;
      const examIdIndex = resultHeaders.indexOf('معرف_الاختبار') || 2;
      const scoreIndex = resultHeaders.indexOf('الدرجة') || 4;
      const totalScoreIndex = resultHeaders.indexOf('الدرجة_النهائية') || 5;
      const dateIndex = resultHeaders.indexOf('تاريخ_الإجراء') || 6;
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          const resultExamId = resultsData[i][examIdIndex];
          
          // البحث عن بيانات الاختبار
          for (let j = 1; j < examsData.length; j++) {
            if (examsData[j][idIndex] == resultExamId) {
              const exam = examsData[j];
              const questionsCount = getExamQuestionsCount(resultExamId);
              
              availableExams.push({
                id: resultExamId,
                name: exam[nameIndex],
                subject: exam[subjectIndex],
                targetClass: exam[classIndex],
                duration: exam[durationIndex],
                totalScore: exam[scoreIndex],
                questionsCount: questionsCount,
                status: 'completed',
                previousScore: resultsData[i][scoreIndex],
                previousDate: resultsData[i][dateIndex]
              });
              break;
            }
          }
        }
      }
    }
    
    return availableExams;
    
  } catch (error) {
    console.error('Error in getAvailableExams:', error);
    return [];
  }
}
// دالة إعداد سجل البوابة
function setupLogSheet() {
  var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
  var logSheet = ss.getSheetByName('السجل');
  
  if (!logSheet) {
    logSheet = ss.insertSheet('السجل');
    var headers = [
      'التاريخ والوقت',
      'نوع الإجراء',
      'الرقم الجامعي',
      'اسم الطالب',
      'التفاصيل',
      'المشرف المسؤول'
    ];
    logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    logSheet.setFrozenRows(1);
  }
  
  return logSheet;
}
// دالة تسجيل الإجراءات في السجل
function logSystemAction(action, details) {
  try {
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      action,
      '',
      '',
      details,
      'بوابة الاختبارات الإلكترونية'
    ];
    logSheet.appendRow(logData);
  } catch (error) {
    console.error('Error logging system action:', error);
  }
}

// جلب نتائج الطالب
function getStudentExamResults(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!resultsSheet) {
      return [];
    }
    
    const resultsData = resultsSheet.getDataRange().getValues();
    const headers = resultsData[0];
    
    // فهارس الأعمدة
    const idIndex = headers.indexOf('معرف_النتيجة') || 0;
    const studentIdIndex = headers.indexOf('الرقم_الجامعي') || 1;
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 2;
    const examNameIndex = headers.indexOf('اسم_الاختبار') || 3;
    const scoreIndex = headers.indexOf('الدرجة') || 4;
    const totalScoreIndex = headers.indexOf('الدرجة_النهائية') || 5;
    const dateIndex = headers.indexOf('تاريخ_الإجراء') || 6;
    const timeIndex = headers.indexOf('الوقت_المستغرق') || 7;
    const answersIndex = headers.indexOf('الإجابات') || 8;
    const subjectIndex = headers.indexOf('المادة') || 9;
    
    const studentResults = [];
    
    for (let i = 1; i < resultsData.length; i++) {
      if (resultsData[i][studentIdIndex] == studentId) {
        studentResults.push({
          id: resultsData[i][idIndex],
          examId: resultsData[i][examIdIndex],
          examName: resultsData[i][examNameIndex],
          subject: resultsData[i][subjectIndex],
          score: resultsData[i][scoreIndex],
          totalScore: resultsData[i][totalScoreIndex],
          date: resultsData[i][dateIndex],
          timeSpent: resultsData[i][timeIndex],
          answers: JSON.parse(resultsData[i][answersIndex] || '{}')
        });
      }
    }
    
    // ترتيب النتائج من الأحدث إلى الأقدم
    studentResults.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    return studentResults;
    
  } catch (error) {
    console.error('Error in getStudentExamResults:', error);
    return [];
  }
}


// جلب نتائج الاختبارات للتصفية
function getExamResults(examIdFilter) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!resultsSheet) {
      return [];
    }
    
    const resultsData = resultsSheet.getDataRange().getValues();
    const headers = resultsData[0];
    
    // فهارس الأعمدة
    const idIndex = headers.indexOf('معرف_النتيجة') || 0;
    const studentIdIndex = headers.indexOf('الرقم_الجامعي') || 1;
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 2;
    const examNameIndex = headers.indexOf('اسم_الاختبار') || 3;
    const scoreIndex = headers.indexOf('الدرجة') || 4;
    const totalScoreIndex = headers.indexOf('الدرجة_النهائية') || 5;
    const dateIndex = headers.indexOf('تاريخ_الإجراء') || 6;
    const studentNameIndex = headers.indexOf('اسم_الطالب') || 10;
    
    const results = [];
    
    for (let i = 1; i < resultsData.length; i++) {
      const result = resultsData[i];
      
      // تطبيق الفلتر إذا كان موجوداً
      if (!examIdFilter || result[examIdIndex] == examIdFilter) {
        results.push({
          id: result[idIndex],
          studentId: result[studentIdIndex],
          studentName: result[studentNameIndex],
          examId: result[examIdIndex],
          examName: result[examNameIndex],
          score: result[scoreIndex],
          totalScore: result[totalScoreIndex],
          date: result[dateIndex]
        });
      }
    }
    
    // ترتيب النتائج من الأحدث إلى الأقدم
    results.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    return results;
    
  } catch (error) {
    console.error('Error in getExamResults:', error);
    return [];
  }
}
// إنشاء أو جلب ورقة
function getOrCreateSheet(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    
    // إنشاء العناوين حسب نوع الورقة
    if (sheetName === 'الاختبارات') {
      const headers = [
        'معرف_الاختبار', 'اسم_الاختبار', 'المادة', 'الفئة_المستهدفة', 
        'المدة', 'الدرجة_النهائية', 'تاريخ_البدء', 'تاريخ_الانتهاء',
        'الوصف', 'الحالة', 'تاريخ_الإنشاء', 'عدد_الأسئلة'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } 
    else if (sheetName === 'أسئلة_الاختبارات') {
      const headers = [
        'معرف_الاختبار', 'رقم_السؤال', 'نص_السؤال', 'الخيارات',
        'الإجابة_الصحيحة', 'النقاط'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    else if (sheetName === 'نتائج_الاختبارات') {
      const headers = [
        'معرف_النتيجة', 'الرقم_الجامعي', 'معرف_الاختبار', 'اسم_الاختبار',
        'الدرجة', 'الدرجة_النهائية', 'تاريخ_الإجراء', 'الوقت_المستغرق',
        'الإجابات', 'المادة', 'اسم_الطالب'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    
    // تنسيق الورقة
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    sheet.autoResizeColumns(1, sheet.getLastColumn());
  }
  
  return sheet;
}

// جلب قائمة المواد
function getSubjectsList() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const subjectsSheet = ss.getSheetByName('المواد');
    
    if (!subjectsSheet) {
      // إذا لم توجد ورقة المواد، ارجع قائمة افتراضية
      return [
        'تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 
        'علم الأمراض', 'الاستعاضة الصناعية', 'تشريح الرأس والحفرة الفموية',
        'مبادئ الإطباق', 'المعلوماتية', 'مواد سنية', 'تشريح رسم ونحت الأسنان',
        'صحة عامة', 'تقويم', 'خزف 2', 'تيجان2', 'تعويضات متحركة جزئية 2',
        'تعويضات متحركة كاملة 2', 'تقويم الأسنان 1', 'خزف الأسنان 1',
        'تعويضات ثابتة 2', 'تطبيقات حاسوبية', 'اللغة الأنكليزية 2',
        'رياضيات', 'راس وعنق', 'قومية', 'خزف4', 'تقويم 2', 'انكليزي 4'
      ];
    }
    
    const data = subjectsSheet.getDataRange().getValues();
    const subjects = [];
    
    // جمع المواد من جميع الصفوف والأعمدة
    for (let i = 0; i < data.length; i++) {
      for (let j = 0; j < data[i].length; j++) {
        if (data[i][j] && data[i][j].toString().trim() !== '') {
          subjects.push(data[i][j].toString().trim());
        }
      }
    }
    
    return subjects.length > 0 ? subjects : [
      'تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 
      'علم الأمراض', 'الاستعاضة الصناعية'
    ];
    
  } catch (error) {
    console.error('Error in getSubjectsList:', error);
    return [
      'تشريح الأسنان', 'مواد طب الأسنان الوقائي', 'علم الأدوية', 
      'علم الأمراض', 'الاستعاضة الصناعية'
    ];
  }
}

// إيقاف اختبار
function deactivateExam(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const examsSheet = ss.getSheetByName('الاختبارات');
    
    if (!examsSheet) {
      return { success: false, message: "ورقة الاختبارات غير موجودة" };
    }
    
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    const idIndex = headers.indexOf('معرف_الاختبار') || 0;
    const statusIndex = headers.indexOf('الحالة') || 9;
    
    for (let i = 1; i < examsData.length; i++) {
      if (examsData[i][idIndex] == examId) {
        examsSheet.getRange(i + 1, statusIndex + 1).setValue('inactive');
        
        // تسجيل في سجل البوابة
        logSystemAction('إيقاف اختبار', `تم إيقاف الاختبار ${examsData[i][1]}`);
        
        return { success: true, message: "تم إيقاف الاختبار بنجاح" };
      }
    }
    
    return { success: false, message: "لم يتم العثور على الاختبار" };
    
  } catch (error) {
    console.error('Error in deactivateExam:', error);
    return { success: false, message: "حدث خطأ: " + error.message };
  }
}

// تفعيل اختبار
function activateExam(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const examsSheet = ss.getSheetByName('الاختبارات');
    
    if (!examsSheet) {
      return { success: false, message: "ورقة الاختبارات غير موجودة" };
    }
    
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    const idIndex = headers.indexOf('معرف_الاختبار') || 0;
    const statusIndex = headers.indexOf('الحالة') || 9;
    
    for (let i = 1; i < examsData.length; i++) {
      if (examsData[i][idIndex] == examId) {
        examsSheet.getRange(i + 1, statusIndex + 1).setValue('active');
        
        // تسجيل في سجل البوابة
        logSystemAction('تفعيل اختبار', `تم تفعيل الاختبار ${examsData[i][1]}`);
        
        return { success: true, message: "تم تفعيل الاختبار بنجاح" };
      }
    }
    
    return { success: false, message: "لم يتم العثور على الاختبار" };
    
  } catch (error) {
    console.error('Error in activateExam:', error);
    return { success: false, message: "حدث خطأ: " + error.message };
  }
}

// دالة مساعدة لتسجيل الإجراءات في السجل
function logSystemAction(action, details) {
  try {
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      action,
      '',
      '',
      details,
      'بوابة الاختبارات الإلكترونية'
    ];
    logSheet.appendRow(logData);
  } catch (error) {
    console.error('Error logging system action:', error);
  }
}

// إنشاء تقارير Excel للاختبارات
function generateExamReport(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    const examsSheet = ss.getSheetByName('الاختبارات');
    
    if (!resultsSheet || !examsSheet) {
      return { success: false, message: "البيانات غير متوفرة" };
    }
    
    // جلب بيانات الاختبار
    const examsData = examsSheet.getDataRange().getValues();
    const examHeaders = examsData[0];
    const idIndex = examHeaders.indexOf('معرف_الاختبار') || 0;
    
    let examName = '';
    let examSubject = '';
    
    for (let i = 1; i < examsData.length; i++) {
      if (examsData[i][idIndex] == examId) {
        examName = examsData[i][examHeaders.indexOf('اسم_الاختبار') || 1];
        examSubject = examsData[i][examHeaders.indexOf('المادة') || 2];
        break;
      }
    }
    
    // جلب نتائج الاختبار
    const resultsData = resultsSheet.getDataRange().getValues();
    const resultHeaders = resultsData[0];
    const examIdIndex = resultHeaders.indexOf('معرف_الاختبار') || 2;
    const studentIdIndex = resultHeaders.indexOf('الرقم_الجامعي') || 1;
    const studentNameIndex = resultHeaders.indexOf('اسم_الطالب') || 10;
    const scoreIndex = resultHeaders.indexOf('الدرجة') || 4;
    const totalScoreIndex = resultHeaders.indexOf('الدرجة_النهائية') || 5;
    const dateIndex = resultHeaders.indexOf('تاريخ_الإجراء') || 6;
    
    const examResults = [];
    
    for (let i = 1; i < resultsData.length; i++) {
      if (resultsData[i][examIdIndex] == examId) {
        examResults.push({
          studentId: resultsData[i][studentIdIndex],
          studentName: resultsData[i][studentNameIndex],
          score: resultsData[i][scoreIndex],
          totalScore: resultsData[i][totalScoreIndex],
          date: resultsData[i][dateIndex],
          percentage: ((resultsData[i][scoreIndex] / resultsData[i][totalScoreIndex]) * 100).toFixed(1)
        });
      }
    }
    
    // إنشاء ملف Excel جديد
    const currentDate = new Date();
    const formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const fileName = `تقرير_${examName}_${formattedDate}`;
    
    const newSS = SpreadsheetApp.create(fileName);
    const sheet = newSS.getActiveSheet();
    
    // العناوين
    const headers = ['الرقم الجامعي', 'اسم الطالب', 'الدرجة', 'الدرجة النهائية', 'النسبة المئوية', 'تاريخ الإجراء'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // البيانات
    const data = examResults.map(result => [
      result.studentId,
      result.studentName,
      result.score,
      result.totalScore,
      result.percentage + '%',
      Utilities.formatDate(new Date(result.date), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm')
    ]);
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
    // الإحصائيات
    const statsRow = data.length + 3;
    sheet.getRange(statsRow, 1).setValue('الإحصائيات:');
    sheet.getRange(statsRow, 1).setFontWeight('bold');
    
    const totalStudents = examResults.length;
    const averageScore = examResults.reduce((sum, result) => sum + parseFloat(result.percentage), 0) / totalStudents;
    const maxScore = Math.max(...examResults.map(result => parseFloat(result.percentage)));
    const minScore = Math.min(...examResults.map(result => parseFloat(result.percentage)));
    
    sheet.getRange(statsRow + 1, 1).setValue('عدد الطلاب:');
    sheet.getRange(statsRow + 1, 2).setValue(totalStudents);
    
    sheet.getRange(statsRow + 2, 1).setValue('متوسط النتائج:');
    sheet.getRange(statsRow + 2, 2).setValue(averageScore.toFixed(1) + '%');
    
    sheet.getRange(statsRow + 3, 1).setValue('أعلى نتيجة:');
    sheet.getRange(statsRow + 3, 2).setValue(maxScore.toFixed(1) + '%');
    
    sheet.getRange(statsRow + 4, 1).setValue('أدنى نتيجة:');
    sheet.getRange(statsRow + 4, 2).setValue(minScore.toFixed(1) + '%');
    
    // التنسيق
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4CAF50')
      .setFontColor('white')
      .setFontWeight('bold');
    
    sheet.autoResizeColumns(1, headers.length);
    
    // نقل الملف إلى مجلد التقارير
    const file = DriveApp.getFileById(newSS.getId());
    const folder = getOrCreateReportsFolder();
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
    
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return {
      success: true,
      message: "تم إنشاء التقرير بنجاح",
      url: file.getUrl(),
      name: fileName
    };
    
  } catch (error) {
    console.error('Error in generateExamReport:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء إنشاء التقرير: " + error.message
    };
  }
}

// إنشاء مجلد التقارير
function getOrCreateReportsFolder() {
  try {
    const folderName = "تقارير الاختبارات";
    const folders = DriveApp.getFoldersByName(folderName);
    
    if (folders.hasNext()) {
      return folders.next();
    } else {
      return DriveApp.createFolder(folderName);
    }
  } catch (error) {
    console.error('Error in getOrCreateReportsFolder:', error);
    throw error;
  }
}
function showStudentExamPage() {
  var template = HtmlService.createTemplateFromFile('student-exam');
  return template.evaluate()
    .setTitle('الاختبارات الإلكترونية - الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function showProfessorExamPage() {
  var template = HtmlService.createTemplateFromFile('professor-exam');
  return template.evaluate()
    .setTitle('إدارة الاختبارات - الأستاذ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function showExamResultsPage() {
  var template = HtmlService.createTemplateFromFile('exam-results');
  return template.evaluate()
    .setTitle('نتائج الاختبارات - الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function initializeExamSheets() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    const examsSheet = getOrCreateSheet(ss, 'الاختبارات');
    const questionsSheet = getOrCreateSheet(ss, 'أسئلة_الاختبارات');
    const resultsSheet = getOrCreateSheet(ss, 'نتائج_الاختبارات');
    
    return {
      success: true,
      message: "تم تهيئة أوراق الاختبارات بنجاح"
    };
  } catch (error) {
    return {
      success: false,
      message: "خطأ في التهيئة: " + error.message
    };
  }
}
function createExam(examData) {
  try {
    console.log('بدء إنشاء اختبار جديد:', JSON.stringify(examData));
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // التحقق من وجود الأوراق أولاً
    const initResult = initializeExamSheets();
    if (!initResult.success) {
      throw new Error(initResult.message);
    }
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    
    // إنشاء معرف فريد للاختبار
    const examId = Utilities.getUuid();
    console.log('تم إنشاء معرف الاختبار:', examId);
    
    // إضافة الاختبار إلى ورقة الاختبارات
    const examRow = [
      examId,
      examData.name,
      examData.subject,
      examData.targetClass,
      examData.duration,
      examData.totalScore,
      examData.startDate,
      examData.endDate,
      examData.description || '',
      'active', // الحالة
      new Date(), // تاريخ الإنشاء
      examData.questions.length // عدد الأسئلة
    ];
    
    console.log('بيانات الاختبار:', examRow);
    
    examsSheet.appendRow(examRow);
    console.log('تم إضافة الاختبار إلى الورقة');
    
    // إضافة الأسئلة إلى ورقة الأسئلة
    let questionsAdded = 0;
    examData.questions.forEach((question, index) => {
      const questionRow = [
        examId,
        index + 1, // رقم السؤال
        question.text,
        question.options.join('|'), // دمج الخيارات بفاصل
        question.correctAnswer,
        question.points
      ];
      
      questionsSheet.appendRow(questionRow);
      questionsAdded++;
    });
    
    console.log('تم إضافة ' + questionsAdded + ' سؤال');
    
    // تسجيل في سجل البوابة
    logSystemAction('إنشاء اختبار', `تم إنشاء اختبار ${examData.name} للمادة ${examData.subject}`);
    
    return {
      success: true,
      message: "تم إنشاء الاختبار بنجاح",
      examId: examId,
      questionsCount: questionsAdded
    };
    
  } catch (error) {
    console.error('Error in createExam:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء إنشاء الاختبار: " + error.message
    };
  }
}

function createExam(examData) {
  try {
    console.log('بدء إنشاء اختبار جديد:', JSON.stringify(examData));
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    const examsSheet = getOrCreateSheet(ss, 'الاختبارات');
    const questionsSheet = getOrCreateSheet(ss, 'أسئلة_الاختبارات');
    
    // إنشاء معرف فريد للاختبار
    const examId = Utilities.getUuid();
    console.log('تم إنشاء معرف الاختبار:', examId);
    
    // تحويل التواريخ إلى تنسيق مناسب
    const startDate = new Date(examData.startDate);
    const endDate = new Date(examData.endDate);
    
    // إضافة الاختبار إلى ورقة الاختبارات
    const examRow = [
      examId,
      examData.name,
      examData.subject,
      examData.targetClass,
      examData.duration,
      examData.totalScore,
      startDate,
      endDate,
      examData.description || '',
      'active', // الحالة
      new Date(), // تاريخ الإنشاء
      examData.questions.length // عدد الأسئلة
    ];
    
    console.log('بيانات الاختبار:', examRow);
    
    examsSheet.appendRow(examRow);
    console.log('تم إضافة الاختبار إلى الورقة');
    
    // إضافة الأسئلة إلى ورقة الأسئلة
    let questionsAdded = 0;
    examData.questions.forEach((question, index) => {
      // التأكد من أن correctAnswer رقم
      const correctAnswer = parseInt(question.correctAnswer) || 0;
      const points = parseInt(question.points) || 1;
      
      const questionRow = [
        examId,
        index + 1, // رقم السؤال
        question.text,
        question.options.join('|'), // دمج الخيارات بفاصل
        correctAnswer,
        points
      ];
      
      questionsSheet.appendRow(questionRow);
      questionsAdded++;
    });
    
    console.log('تم إضافة ' + questionsAdded + ' سؤال');
    
    // تسجيل في سجل البوابة
    logSystemAction('إنشاء اختبار', `تم إنشاء اختبار ${examData.name} للمادة ${examData.subject}`);
    
    return {
      success: true,
      message: "تم إنشاء الاختبار بنجاح",
      examId: examId,
      questionsCount: questionsAdded
    };
    
  } catch (error) {
    console.error('Error in createExam:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء إنشاء الاختبار: " + error.message
    };
  }
}
function getOrCreateSheet(ss, sheetName) {
  try {
    let sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      console.log('إنشاء ورقة جديدة: ' + sheetName);
      sheet = ss.insertSheet(sheetName);
      
      // إنشاء العناوين حسب نوع الورقة
      let headers = [];
      if (sheetName === 'الاختبارات') {
        headers = [
          'معرف_الاختبار', 'اسم_الاختبار', 'المادة', 'الفئة_المستهدفة', 
          'المدة', 'الدرجة_النهائية', 'تاريخ_البدء', 'تاريخ_الانتهاء',
          'الوصف', 'الحالة', 'تاريخ_الإنشاء', 'عدد_الأسئلة'
        ];
      } 
      else if (sheetName === 'أسئلة_الاختبارات') {
        headers = [
          'معرف_الاختبار', 'رقم_السؤال', 'نص_السؤال', 'الخيارات',
          'الإجابة_الصحيحة', 'النقاط'
        ];
      }
      else if (sheetName === 'نتائج_الاختبارات') {
        headers = [
          'معرف_النتيجة', 'الرقم_الجامعي', 'معرف_الاختبار', 'اسم_الاختبار',
          'الدرجة', 'الدرجة_النهائية', 'تاريخ_الإجراء', 'الوقت_المستغرق',
          'الإجابات', 'المادة', 'اسم_الطالب'
        ];
      }
      
      if (headers.length > 0) {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        
        // تنسيق الورقة
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, headers.length)
          .setBackground('#4CAF50')
          .setFontColor('white')
          .setFontWeight('bold');
        
        sheet.autoResizeColumns(1, headers.length);
      }
      
      console.log('تم إنشاء وتنسيق ورقة: ' + sheetName);
    } else {
      console.log('الورقة موجودة مسبقاً: ' + sheetName);
    }
    
    return sheet;
  } catch (error) {
    console.error('Error in getOrCreateSheet:', error);
    throw error;
  }
}
function testData() {
  const testExam = {
    name: 'اختبار تجريبي',
    subject: 'تشريح الأسنان',
    targetClass: 'أ',
    duration: 30,
    totalScore: 100,
    startDate: new Date(),
    endDate: new Date(Date.now() + 7 * 24 * 60 * 60 * 1000), // بعد أسبوع
    description: 'هذا اختبار تجريبي',
    questions: [
      {
        text: 'ما هو عدد أسنان الإنسان البالغ؟',
        options: ['28', '30', '32', '36'],
        correctAnswer: 2,
        points: 10
      }
    ],
    status: 'active'
  };
  
  console.log('بيانات الاختبار التجريبي:', testExam);
  
  google.script.run
    .withSuccessHandler(function(result) {
      console.log('نتيجة الاختبار:', result);
      alert('نتيجة الاختبار: ' + JSON.stringify(result));
    })
    .withFailureHandler(function(error) {
      console.error('خطأ في الاختبار:', error);
      alert('خطأ في الاختبار: ' + error.message);
    })
    .createExam(testExam);
}
// دالة محسنة لجلب بيانات الطلاب
function getStudentsData() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      return {
        success: false,
        message: "❌ ورقة الطلاب غير موجودة",
        data: []
      };
    }
    
    var data = mainSheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return {
        success: true,
        message: "لا توجد بيانات طلاب",
        data: []
      };
    }
    
    var headers = data[0];
    var students = [];
    
    // تسجيل العناوين للتصحيح
    console.log('عناوين الأعمدة:', headers);
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() !== '') {
        var student = {
          id: data[i][0] || '',
          password: data[i][1] || '',
          name: data[i][2] || '',
          yearMajor: data[i][3] || '',
          note: data[i][4] || '',
          email: data[i][5] || ''
        };
        students.push(student);
        
        // تسجيل بيانات الطالب للتصحيح
        if (i <= 3) { // تسجيل أول 3 طلاب فقط للتصحيح
          console.log('طالب نموذجي:', student);
        }
      }
    }
    
    return {
      success: true,
      message: "تم جلب بيانات الطلاب بنجاح",
      data: students,
      total: students.length
    };
    
  } catch (error) {
    console.error('Error in getStudentsData:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب بيانات الطلاب: " + error.message,
      data: []
    };
  }
}

// دالة بديلة لجلب بيانات الطلاب بتنسيق مختلف
function getStudentsDataAlternative() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      // محاولة العثور على الورقة بأسماء مختلفة
      var sheets = ss.getSheets();
      var sheetNames = sheets.map(function(sheet) {
        return sheet.getName();
      });
      console.log('الأوراق المتاحة:', sheetNames);
      
      return {
        success: false,
        message: "❌ ورقة الطلاب غير موجودة. الأوراق المتاحة: " + sheetNames.join(', '),
        data: []
      };
    }
    
    var data = mainSheet.getDataRange().getValues();
    console.log('عدد الصفوف في الورقة:', data.length);
    console.log('عدد الأعمدة في الصف الأول:', data[0].length);
    
    if (data.length <= 1) {
      return {
        success: true,
        message: "لا توجد بيانات طلاب في الورقة",
        data: []
      };
    }
    
    var students = [];
    var headers = data[0];
    
    // عرض العناوين لفهم هيكل البيانات
    console.log('هيكل البيانات:');
    headers.forEach(function(header, index) {
      console.log('العمود ' + (index + 1) + ': ' + header);
    });
    
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      
      // استخدام الفهرس الرقمي كبديل إذا كانت العناوين غير واضحة
      var student = {
        id: row[0] || 'غير محدد',
        password: row[1] || '',
        name: row[2] || 'غير معروف',
        yearMajor: row[3] || '',
        note: row[4] || '',
        email: row[5] || '',
        phone: row[6] || '',
        registrationType: row[7] || '',
        studentClass: row[10] || ''
      };
      
      // تخطي الصفوف الفارغة
      if (student.id !== 'غير محدد' && student.name !== 'غير معروف') {
        students.push(student);
      }
    }
    
    return {
      success: true,
      message: "تم جلب " + students.length + " طالب بنجاح",
      data: students,
      total: students.length,
      sample: students.length > 0 ? students[0] : null
    };
    
  } catch (error) {
    console.error('Error in getStudentsDataAlternative:', error);
    return {
      success: false,
      message: "حدث خطأ: " + error.message,
      data: []
    };
  }
}

// دالة لفحص هيكل ورقة الطلاب
function debugStudentsSheet() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      return {
        success: false,
        message: "❌ ورقة الطلاب غير موجودة"
      };
    }
    
    var data = mainSheet.getDataRange().getValues();
    var headers = data[0];
    
    // تحليل هيكل البيانات
    var structure = [];
    for (var i = 0; i < headers.length; i++) {
      structure.push({
        column: i + 1,
        header: headers[i] || '(فارغ)',
        sample: data[1] ? data[1][i] : 'لا توجد بيانات'
      });
    }
    
    // أول 5 صفوف من البيانات
    var sampleData = [];
    for (var i = 1; i < Math.min(data.length, 6); i++) {
      sampleData.push(data[i]);
    }
    
    return {
      success: true,
      message: "تم فحص هيكل الورقة",
      totalRows: data.length,
      totalColumns: headers.length,
      structure: structure,
      sampleData: sampleData
    };
    
  } catch (error) {
    return {
      success: false,
      message: "خطأ في الفحص: " + error.message
    };
  }
}
// دالة محسنة ومضمونة لإرسال بريد الإنذار
function sendWarningEmailCorrected(email, studentName, studentId, warningType, warningReason, warningDetails) {
  try {
    console.log('🚀 بدء إرسال بريد إنذار إلى:', email);
    
    // تنظيف البريد الإلكتروني
    email = email.toString().trim().toLowerCase();
    
    if (!email || email === '') {
      console.error('❌ البريد الإلكتروني فارغ');
      return false;
    }
    
    // التحقق من صحة البريد الإلكتروني
    if (!isValidEmail(email)) {
      console.error('❌ البريد الإلكتروني غير صالح:', email);
      return false;
    }
    
    var subject = `إنذار ${warningType} - بوابة الطالب - المعهد التقاني لطب الأسنان`;
    
    var body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #fff9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #e74c3c; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة المتابعة الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 25px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05); border: 2px solid #e74c3c;">
        <div style="text-align: center; margin-bottom: 20px;">
          <span style="font-size: 48px; color: #e74c3c;">⚠️</span>
          <h3 style="color: #e74c3c; margin-top: 10px;">تنبيه: لقد تلقيت إنذاراً</h3>
        </div>
        
        <div style="background: #fff5f5; padding: 20px; border-radius: 8px; margin: 20px 0;">
          <p style="margin: 0; font-weight: bold; color: #e74c3c; text-align: center;">تفاصيل الإنذار</p>
          <hr style="border: none; border-top: 1px solid #ffcccc; margin: 15px 0;">
          <p style="margin: 8px 0;"><strong>الاسم:</strong> ${studentName || "غير معروف"}</p>
          <p style="margin: 8px 0;"><strong>الرقم الجامعي:</strong> ${studentId || "غير معروف"}</p>
          <p style="margin: 8px 0;"><strong>نوع الإنذار:</strong> ${warningType}</p>
          <p style="margin: 8px 0;"><strong>السبب:</strong> ${warningReason}</p>
          <p style="margin: 8px 0;"><strong>التفاصيل:</strong> ${warningDetails}</p>
          <p style="margin: 8px 0;"><strong>التاريخ:</strong> ${new Date().toLocaleDateString('ar-EG')}</p>
        </div>
        
        <div style="background: #fffaf0; padding: 15px; border-radius: 8px; margin: 20px 0; border: 1px solid #ffeaa7;">
          <p style="margin: 0; font-weight: bold; color: #e67e22;">إجراء مطلوب</p>
          <hr style="border: none; border-top: 1px solid #ffeaa7; margin: 10px 0;">
          <p style="margin: 8px 0;">يرجى مراجعة إدارة المعهد خلال 3 أيام عمل لمناقشة هذا الإنذار.</p>
          <p style="margin: 8px 0;">عدم المراجعة قد يؤدي إلى إجراءات تأديبية إضافية.</p>
        </div>
        
        <p style="text-align: center; color: #666; margin-top: 30px;">
          هذا البريد الإلكتروني تم إنشاؤه تلقائياً، يرجى عدم الرد عليه.
        </p>
      </div>
      
      <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
        <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان - جميع الحقوق محفوظة</p>
      </div>
    </div>
    `;
    
    var plainTextBody = `
إنذار ${warningType}
المعهد التقاني لطب الأسنان - بوابة المتابعة الإلكتروني

تفاصيل الإنذار:
الاسم: ${studentName}
الرقم الجامعي: ${studentId}
نوع الإنذار: ${warningType}
السبب: ${warningReason}
التفاصيل: ${warningDetails}
التاريخ: ${new Date().toLocaleDateString('ar-EG')}

يرجى مراجعة إدارة المعهد خلال 3 أيام عمل لمناقشة هذا الإنذار.
عدم المراجعة قد يؤدي إلى إجراءات تأديبية إضافية.

هذا البريد الإلكتروني تم إنشاؤه تلقائياً، يرجى عدم الرد عليه.
    `;
    
    // المحاولة الأولى: استخدام MailApp
    try {
      console.log('🔄 المحاولة 1: استخدام MailApp...');
      MailApp.sendEmail({
        to: email,
        subject: subject,
        htmlBody: body,
        body: plainTextBody
      });
      console.log('✅ تم إرسال البريد الإلكتروني بنجاح عبر MailApp');
      return true;
    } catch (mailError) {
      console.warn('⚠️ فشل الإرسال عبر MailApp:', mailError.toString());
      
      // المحاولة الثانية: استخدام GmailApp
      try {
        console.log('🔄 المحاولة 2: استخدام GmailApp...');
        GmailApp.sendEmail(email, subject, plainTextBody, {
          htmlBody: body,
          name: "بوابة الطالب - المعهد التقاني لطب الأسنان"
        });
        console.log('✅ تم إرسال البريد الإلكتروني بنجاح عبر GmailApp');
        return true;
      } catch (gmailError) {
        console.error('❌ فشل الإرسال عبر GmailApp:', gmailError.toString());
        
        // المحاولة الثالثة: إرسال بسيط بدون HTML
        try {
          console.log('🔄 المحاولة 3: إرسال نصي فقط...');
          MailApp.sendEmail(email, subject, plainTextBody);
          console.log('✅ تم إرسال البريد الإلكتروني بنجاح (نسخة نصية فقط)');
          return true;
        } catch (simpleError) {
          console.error('❌ فشل جميع محاولات الإرسال:', simpleError.toString());
          return false;
        }
      }
    }
    
  } catch (error) {
    console.error('❌ خطأ غير متوقع في sendWarningEmailCorrected:', error.toString());
    return false;
  }
}

// دالة التحقق من صحة البريد الإلكتروني
function isValidEmail(email) {
  var re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email);
}


// دالة محسنة لجلب الاختبارات المتاحة للطالب
function getAvailableExams(studentId) {
  try {
    console.log('🔍 جاري جلب الاختبارات للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet) {
      console.error('❌ ورقة الاختبارات غير موجودة');
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentClass = studentData.studentClass || 'أ';
    
    console.log('👤 بيانات الطالب:', { studentClass: studentClass, studentName: studentData.name });
    
    // جلب جميع الاختبارات النشطة
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    console.log('📊 عدد الاختبارات في الورقة:', examsData.length - 1);
    
    // البحث عن مواقع الأعمدة
    const idIndex = findColumnIndex(headers, ['معرف_الاختبار', 'معرف']);
    const nameIndex = findColumnIndex(headers, ['اسم_الاختبار', 'اسم']);
    const subjectIndex = findColumnIndex(headers, ['المادة']);
    const classIndex = findColumnIndex(headers, ['الفئة_المستهدفة', 'الفئة']);
    const durationIndex = findColumnIndex(headers, ['المدة']);
    const scoreIndex = findColumnIndex(headers, ['الدرجة_النهائية', 'الدرجة']);
    const startIndex = findColumnIndex(headers, ['تاريخ_البدء', 'البدء']);
    const endIndex = findColumnIndex(headers, ['تاريخ_الانتهاء', 'الانتهاء']);
    const statusIndex = findColumnIndex(headers, ['الحالة']);
    
    const now = new Date();
    const availableExams = [];
    
    console.log('📍 مواقع الأعمدة:', {
      idIndex, nameIndex, subjectIndex, classIndex, 
      durationIndex, scoreIndex, startIndex, endIndex, statusIndex
    });
    
    // جلب نتائج الطالب السابقة
    let previousResults = [];
    if (resultsSheet && resultsSheet.getLastRow() > 1) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = findColumnIndex(resultHeaders, ['الرقم_الجامعي', 'الرقم']);
      const examIdIndex = findColumnIndex(resultHeaders, ['معرف_الاختبار', 'معرف']);
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          previousResults.push(resultsData[i][examIdIndex]);
        }
      }
    }
    
    console.log('📝 الاختبارات السابقة للطالب:', previousResults);
    
    // تصفية الاختبارات المتاحة
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[idIndex];
      const examClass = exam[classIndex];
      const startDate = new Date(exam[startIndex]);
      const endDate = new Date(exam[endIndex]);
      const status = exam[statusIndex];
      
      console.log(`🔍 فحص الاختبار ${i}:`, {
        id: examId,
        name: exam[nameIndex],
        class: examClass,
        status: status,
        startDate: startDate,
        endDate: endDate,
        now: now
      });
      
      // التحقق من:
      // 1. أن الاختبار نشط
      // 2. أن الوقت الحالي بين تاريخ البدء والانتهاء
      // 3. أن الفئة المستهدفة تتطابق مع فئة الطالب أو "all"
      // 4. أن الطالب لم يجرِ الاختبار من قبل
      const isActive = status === 'active' || status === 'نشط';
      const isInTime = now >= startDate && now <= endDate;
      const isForStudentClass = examClass === 'all' || examClass === studentClass || !examClass;
      const notTakenBefore = !previousResults.includes(examId);
      
      console.log(`✅ شروط الاختبار ${i}:`, {
        isActive, isInTime, isForStudentClass, notTakenBefore
      });
      
      if (isActive && isInTime && isForStudentClass && notTakenBefore) {
        // جلب عدد الأسئلة
        const questionsCount = getExamQuestionsCount(examId);
        
        const availableExam = {
          id: examId,
          name: exam[nameIndex] || 'اختبار بدون اسم',
          subject: exam[subjectIndex] || 'غير محدد',
          targetClass: examClass,
          duration: exam[durationIndex] || 30,
          totalScore: exam[scoreIndex] || 100,
          questionsCount: questionsCount,
          status: 'available'
        };
        
        console.log('🎯 اختبار متاح:', availableExam);
        availableExams.push(availableExam);
      }
    }
    
    console.log('✅ الاختبارات المتاحة النهائية:', availableExams.length);
    return availableExams;
    
  } catch (error) {
    console.error('❌ Error in getAvailableExams:', error);
    return [];
  }
}

// دالة تهيئة أوراق الاختبارات
function initializeExamSheets() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء ورقة الاختبارات إذا لم تكن موجودة
    let examsSheet = ss.getSheetByName('الاختبارات');
    if (!examsSheet) {
      examsSheet = ss.insertSheet('الاختبارات');
      const headers = [
        'معرف_الاختبار', 'اسم_الاختبار', 'المادة', 'الفئة_المستهدفة', 
        'المدة', 'الدرجة_النهائية', 'تاريخ_البدء', 'تاريخ_الانتهاء',
        'الوصف', 'الحالة', 'تاريخ_الإنشاء', 'عدد_الأسئلة'
      ];
      examsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // إضافة اختبار تجريبي
      const sampleExam = [
        Utilities.getUuid(),
        'اختبار تجريبي في تشريح الأسنان',
        'تشريح الأسنان',
        'all',
        30, // 30 دقيقة
        100, // 100 درجة
        new Date(),
        new Date(Date.now() + 7 * 24 * 60 * 60 * 1000), // بعد أسبوع
        'هذا اختبار تجريبي للطلاب',
        'active',
        new Date(),
        3 // 3 أسئلة
      ];
      examsSheet.appendRow(sampleExam);
    }
    
    // إنشاء ورقة الأسئلة إذا لم تكن موجودة
    let questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    if (!questionsSheet) {
      questionsSheet = ss.insertSheet('أسئلة_الاختبارات');
      const headers = [
        'معرف_الاختبار', 'رقم_السؤال', 'نص_السؤال', 'الخيارات',
        'الإجابة_الصحيحة', 'النقاط'
      ];
      questionsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // الحصول على معرف الاختبار التجريبي
      const examsData = examsSheet.getDataRange().getValues();
      const examId = examsData[1][0]; // أول اختبار بعد العناوين
      
      // إضافة أسئلة تجريبية
      const sampleQuestions = [
        [examId, 1, 'ما هو عدد أسنان الإنسان البالغ؟', '28|30|32|36', 2, 30],
        [examId, 2, 'أي من هذه الأسنان يسمى الناب؟', 'القاطع|الضاحك|الرحى|الأنياب', 3, 35],
        [examId, 3, 'ما هي الوظيفة الرئيسية للأسنان الأمامية؟', 'المضغ|التقطيع|الطحن|الكلام', 1, 35]
      ];
      
      sampleQuestions.forEach(question => {
        questionsSheet.appendRow(question);
      });
    }
    
    // إنشاء ورقة النتائج إذا لم تكن موجودة
    let resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    if (!resultsSheet) {
      resultsSheet = ss.insertSheet('نتائج_الاختبارات');
      const headers = [
        'معرف_النتيجة', 'الرقم_الجامعي', 'معرف_الاختبار', 'اسم_الاختبار',
        'الدرجة', 'الدرجة_النهائية', 'تاريخ_الإجراء', 'الوقت_المستغرق',
        'الإجابات', 'المادة', 'اسم_الطالب'
      ];
      resultsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    
    // تنسيق جميع الأوراق
    [examsSheet, questionsSheet, resultsSheet].forEach(sheet => {
      if (sheet) {
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, sheet.getLastColumn())
          .setBackground('#4CAF50')
          .setFontColor('white')
          .setFontWeight('bold');
        sheet.autoResizeColumns(1, sheet.getLastColumn());
      }
    });
    
    return true;
    
  } catch (error) {
    console.error('Error in initializeExamSheets:', error);
    return false;
  }
}

// دالة مساعدة للعثور على فهرس العمود
function findColumnIndex(headers, possibleNames) {
  for (let i = 0; i < headers.length; i++) {
    const header = headers[i] ? headers[i].toString().trim().toLowerCase() : '';
    for (const name of possibleNames) {
      if (header.includes(name.toLowerCase())) {
        return i;
      }
    }
  }
  return 0; // العودة للعمود الأول إذا لم يتم العثور
}

// دالة لجلب عدد أسئلة الاختبار
function getExamQuestionsCount(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    
    if (!questionsSheet) {
      return 0;
    }
    
    const questionsData = questionsSheet.getDataRange().getValues();
    const headers = questionsData[0];
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 0;
    
    let count = 0;
    
    for (let i = 1; i < questionsData.length; i++) {
      if (questionsData[i][examIdIndex] == examId) {
        count++;
      }
    }
    
    return count;
    
  } catch (error) {
    console.error('Error in getExamQuestionsCount:', error);
    return 0;
  }
}

// دالة تسجيل الإجراءات في السجل
function logSystemAction(action, details) {
  try {
    const logSheet = setupLogSheet();
    const logData = [
      new Date(),
      action,
      '',
      '',
      details,
      'بوابة الاختبارات الإلكترونية'
    ];
    logSheet.appendRow(logData);
  } catch (error) {
    console.error('Error logging system action:', error);
  }
}
// دالة التحقق من تسجيل دخول المشرف
function verifyAdminLogin(username, password) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const adminsSheet = ss.getSheetByName('المشرفين');
    
    if (!adminsSheet) {
      return { 
        success: false, 
        message: "❌ ورقة المشرفين غير موجودة" 
      };
    }
    
    const data = adminsSheet.getDataRange().getValues();
    const headers = data[0];
    
    // البحث عن مواقع الأعمدة
    const usernameIndex = findColumnIndex(headers, ['اسم المستخدم', 'username', 'user']);
    const passwordIndex = findColumnIndex(headers, ['كلمة المرور', 'password', 'pw']);
    const nameIndex = findColumnIndex(headers, ['الاسم', 'name']);
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowUsername = row[usernameIndex] ? row[usernameIndex].toString().trim() : '';
      const rowPassword = row[passwordIndex] ? row[passwordIndex].toString().trim() : '';
      
      if (rowUsername === username && rowPassword === password) {
        const admin = {
          username: rowUsername,
          name: row[nameIndex] || 'مشرف',
          id: i
        };
        
        return {
          success: true,
          admin: admin,
          message: "تم تسجيل الدخول بنجاح"
        };
      }
    }
    
    return { 
      success: false, 
      message: "❌ اسم المستخدم أو كلمة المرور غير صحيحة" 
    };
    
  } catch (error) {
    console.error('Error in verifyAdminLogin:', error);
    return { 
      success: false, 
      message: "حدث خطأ أثناء تسجيل الدخول: " + error.message 
    };
  }
}

// دالة إنشاء اختبار جديد
function createNewExam(examData) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    
    // إنشاء معرف فريد للاختبار
    const examId = Utilities.getUuid();
    
    // إضافة الاختبار إلى ورقة الاختبارات
    const examRow = [
      examId,
      examData.name,
      examData.subject,
      examData.targetClass,
      examData.duration,
      examData.totalScore,
      new Date(examData.startDate),
      new Date(examData.endDate),
      examData.description || '',
      examData.status,
      new Date(),
      examData.questions.length
    ];
    
    examsSheet.appendRow(examRow);
    
    // إضافة الأسئلة إلى ورقة الأسئلة
    examData.questions.forEach((question, index) => {
      const questionRow = [
        examId,
        index + 1,
        question.text,
        question.options.join('|'),
        question.correctAnswer,
        question.points
      ];
      
      questionsSheet.appendRow(questionRow);
    });
    
    // تسجيل في سجل البوابة
    logSystemAction('إنشاء اختبار', 
      `تم إنشاء اختبار جديد: ${examData.name} - المادة: ${examData.subject} - عدد الأسئلة: ${examData.questions.length}`);
    
    return {
      success: true,
      message: "تم إنشاء الاختبار بنجاح",
      examId: examId,
      questionsCount: examData.questions.length
    };
    
  } catch (error) {
    console.error('Error in createNewExam:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء إنشاء الاختبار: " + error.message
    };
  }
}

// دالة جلب جميع الاختبارات
function getAllExams() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const examsSheet = ss.getSheetByName('الاختبارات');
    
    if (!examsSheet) {
      return [];
    }
    
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    const idIndex = headers.indexOf('معرف_الاختبار') || 0;
    const nameIndex = headers.indexOf('اسم_الاختبار') || 1;
    const subjectIndex = headers.indexOf('المادة') || 2;
    const statusIndex = headers.indexOf('الحالة') || 9;
    
    const exams = [];
    
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const questionsCount = getExamQuestionsCount(exam[idIndex]);
      
      exams.push({
        id: exam[idIndex],
        name: exam[nameIndex] || 'غير معروف',
        subject: exam[subjectIndex] || 'غير معروف',
        status: exam[statusIndex] || 'inactive',
        questionsCount: questionsCount
      });
    }
    
    return exams;
    
  } catch (error) {
    console.error('Error in getAllExams:', error);
    return [];
  }
}

// دالة حذف الاختبار
function deleteExam(examId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const examsSheet = ss.getSheetByName('الاختبارات');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet) {
      return { success: false, message: "ورقة الاختبارات غير موجودة" };
    }
    
    let deleted = false;
    
    // حذف من ورقة الاختبارات
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    const idIndex = headers.indexOf('معرف_الاختبار') || 0;
    
    for (let i = examsData.length - 1; i >= 1; i--) {
      if (examsData[i][idIndex] === examId) {
        examsSheet.deleteRow(i + 1);
        deleted = true;
        break;
      }
    }
    
    // حذف الأسئلة المرتبطة
    if (questionsSheet) {
      const questionsData = questionsSheet.getDataRange().getValues();
      const qHeaders = questionsData[0];
      const qExamIdIndex = qHeaders.indexOf('معرف_الاختبار') || 0;
      
      for (let i = questionsData.length - 1; i >= 1; i--) {
        if (questionsData[i][qExamIdIndex] === examId) {
          questionsSheet.deleteRow(i + 1);
        }
      }
    }
    
    // حذف النتائج المرتبطة
    if (resultsSheet) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const rHeaders = resultsData[0];
      const rExamIdIndex = rHeaders.indexOf('معرف_الاختبار') || 2;
      
      for (let i = resultsData.length - 1; i >= 1; i--) {
        if (resultsData[i][rExamIdIndex] === examId) {
          resultsSheet.deleteRow(i + 1);
        }
      }
    }
    
    if (deleted) {
      logSystemAction('حذف اختبار', `تم حذف الاختبار ${examId}`);
      return { success: true, message: "تم حذف الاختبار بنجاح" };
    } else {
      return { success: false, message: "لم يتم العثور على الاختبار" };
    }
    
  } catch (error) {
    console.error('Error in deleteExam:', error);
    return { success: false, message: "حدث خطأ أثناء حذف الاختبار: " + error.message };
  }
}
// دالة عرض صفحة إنشاء الاختبارات
function showCreateExamsPage() {
  var template = HtmlService.createTemplateFromFile('create-exams');
  return template.evaluate()
    .setTitle('إنشاء الاختبارات - المشرف')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
// دالة لفحص وفحص بيانات الاختبارات
function debugExamData(studentId) {
  try {
    console.log('🔍 بدء فحص بيانات الاختبارات للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    console.log('👤 بيانات الطالب:', studentData);
    
    // جلب جميع الاختبارات
    const examsSheet = ss.getSheetByName('الاختبارات');
    if (!examsSheet) {
      return { success: false, message: "❌ ورقة الاختبارات غير موجودة" };
    }
    
    const examsData = examsSheet.getDataRange().getValues();
    console.log('📊 إجمالي الاختبارات في الورقة:', examsData.length - 1);
    
    // عرض أول 5 اختبارات للفحص
    const sampleExams = [];
    for (let i = 1; i < Math.min(examsData.length, 6); i++) {
      sampleExams.push({
        row: i + 1,
        data: examsData[i]
      });
    }
    
    // جلب الاختبارات المتاحة للطالب
    const availableExams = getAvailableExams(studentId);
    
    return {
      success: true,
      studentData: studentData,
      totalExams: examsData.length - 1,
      sampleExams: sampleExams,
      availableExams: availableExams,
      availableCount: availableExams.length,
      headers: examsData[0]
    };
    
  } catch (error) {
    console.error('Error in debugExamData:', error);
    return { success: false, error: error.message };
  }
}
// دالة محسنة ومفصلة لجلب الاختبارات المتاحة
function getAvailableExamsDetailed(studentId) {
  try {
    console.log('🎯 بدء جلب الاختبارات المتاحة للطالب:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    initializeExamSheets();
    
    const examsSheet = ss.getSheetByName('الاختبارات');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!examsSheet || examsSheet.getLastRow() <= 1) {
      console.log('⚠️ لا توجد اختبارات في الورقة');
      return [];
    }
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentClass = studentData.studentClass || 'أ';
    
    console.log('👤 بيانات الطالب:', { 
      studentId: studentId,
      studentClass: studentClass,
      studentName: studentData.name 
    });
    
    // جلب جميع الاختبارات
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    console.log('📋 عناوين الاختبارات:', headers);
    console.log('📊 عدد الاختبارات:', examsData.length - 1);
    
    // البحث عن مواقع الأعمدة بدقة
    const idIndex = findColumnIndex(headers, ['معرف_الاختبار', 'معرف']);
    const nameIndex = findColumnIndex(headers, ['اسم_الاختبار', 'اسم']);
    const subjectIndex = findColumnIndex(headers, ['المادة']);
    const classIndex = findColumnIndex(headers, ['الفئة_المستهدفة', 'الفئة']);
    const durationIndex = findColumnIndex(headers, ['المدة']);
    const scoreIndex = findColumnIndex(headers, ['الدرجة_النهائية', 'الدرجة']);
    const startIndex = findColumnIndex(headers, ['تاريخ_البدء', 'البدء']);
    const endIndex = findColumnIndex(headers, ['تاريخ_الانتهاء', 'الانتهاء']);
    const statusIndex = findColumnIndex(headers, ['الحالة']);
    
    console.log('📍 مواقع الأعمدة:', {
      idIndex, nameIndex, subjectIndex, classIndex, 
      durationIndex, scoreIndex, startIndex, endIndex, statusIndex
    });
    
    const now = new Date();
    const availableExams = [];
    
    // جلب نتائج الطالب السابقة
    let previousResults = [];
    if (resultsSheet && resultsSheet.getLastRow() > 1) {
      const resultsData = resultsSheet.getDataRange().getValues();
      const resultHeaders = resultsData[0];
      const studentIdIndex = findColumnIndex(resultHeaders, ['الرقم_الجامعي', 'الرقم']);
      const examIdIndex = findColumnIndex(resultHeaders, ['معرف_الاختبار', 'معرف']);
      
      for (let i = 1; i < resultsData.length; i++) {
        if (resultsData[i][studentIdIndex] == studentId) {
          previousResults.push(resultsData[i][examIdIndex]);
        }
      }
    }
    
    console.log('📝 الاختبارات السابقة للطالب:', previousResults);
    
    // فحص كل اختبار بالتفصيل
    for (let i = 1; i < examsData.length; i++) {
      const exam = examsData[i];
      const examId = exam[idIndex];
      const examName = exam[nameIndex] || 'غير معروف';
      const examClass = exam[classIndex] || 'all';
      const startDate = new Date(exam[startIndex]);
      const endDate = new Date(exam[endIndex]);
      const status = exam[statusIndex] || 'inactive';
      
      // تسجيل تفاصيل كل اختبار للفحص
      console.log(`\n🔍 فحص الاختبار ${i}:`, {
        id: examId,
        name: examName,
        class: examClass,
        status: status,
        startDate: startDate,
        endDate: endDate,
        now: now
      });
      
      // التحقق من الشروط بالتفصيل
      const isActive = status === 'active' || status === 'نشط' || status === 'مفعل';
      const isInTime = now >= startDate && now <= endDate;
      const isForStudentClass = examClass === 'all' || examClass === studentClass || !examClass || examClass === '';
      const notTakenBefore = !previousResults.includes(examId);
      
      console.log(`✅ شروط الاختبار ${i}:`, {
        isActive, isInTime, isForStudentClass, notTakenBefore
      });
      
      // إذا اجتمعت جميع الشروط
      if (isActive && isInTime && isForStudentClass && notTakenBefore) {
        // جلب عدد الأسئلة
        const questionsCount = getExamQuestionsCount(examId);
        
        const availableExam = {
          id: examId,
          name: examName,
          subject: exam[subjectIndex] || 'غير محدد',
          targetClass: examClass,
          duration: exam[durationIndex] || 30,
          totalScore: exam[scoreIndex] || 100,
          questionsCount: questionsCount,
          status: 'available',
          startDate: startDate,
          endDate: endDate
        };
        
        console.log('🎯 اختبار متاح:', availableExam);
        availableExams.push(availableExam);
      } else {
        console.log('❌ اختبار غير متاح:', {
          isActive, isInTime, isForStudentClass, notTakenBefore
        });
      }
    }
    
    console.log('✅ الاختبارات المتاحة النهائية:', availableExams.length);
    return availableExams;
    
  } catch (error) {
    console.error('❌ Error in getAvailableExamsDetailed:', error);
    return [];
  }
}
// دالة مصححة تماماً لجلب بيانات الطلاب
function getStudentsDataCorrected() {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      return {
        success: false,
        message: "❌ ورقة الطلاب غير موجودة",
        data: []
      };
    }
    
    var data = mainSheet.getDataRange().getValues();
    var headers = data[0];
    
    console.log('🔍 جميع عناوين الأعمدة:', headers);
    
    // البحث الدقيق عن مواقع الأعمدة بناءً على هيكلك
    var idIndex = 0; // العمود A - الرقم الجامعي
    var passwordIndex = 1; // العمود B - كلمة السر
    var firstNameIndex = 2; // العمود C - الاسم الأول
    var fatherNameIndex = 3; // العمود D - اسم الأب
    var motherNameIndex = 4; // العمود E - اسم الأم
    var departmentIndex = 5; // العمود F - القسم
    var phoneIndex = 6; // العمود G - الهاتف
    var registrationTypeIndex = 7; // العمود H - نوع التسجيل
    var noteIndex = 8; // العمود I - ملاحظات
    var emailIndex = 9; // العمود J - البريد الإلكتروني
    var classIndex = 10; // العمود K - الفئة
    
    var students = [];
    
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var studentId = row[idIndex] ? row[idIndex].toString().trim() : '';
      
      if (studentId !== '') {
        // بناء الاسم الثلاثي بشكل صحيح
        var firstName = row[firstNameIndex] || '';
        var fatherName = row[fatherNameIndex] || '';
        var motherName = row[motherNameIndex] || '';
        
        // الاسم الكامل: الاسم + اسم الأب + اسم الأم
        var fullName = firstName;
        if (fatherName) fullName += ' ' + fatherName;
        if (motherName) fullName += ' ' + motherName;
        
        var student = {
          id: studentId,
          password: row[passwordIndex] || '',
          name: fullName.trim(),
          firstName: firstName,
          fatherName: fatherName,
          motherName: motherName,
          department: row[departmentIndex] || '',
          phone: row[phoneIndex] || '',
          registrationType: row[registrationTypeIndex] || '',
          note: row[noteIndex] || '',
          email: row[emailIndex] || '',
          studentClass: row[classIndex] || '',
          yearMajor: row[departmentIndex] || '' // استخدام القسم كبديل
        };
        
        students.push(student);
        
        // تسجيل أول طالب للتصحيح
        if (i === 1) {
          console.log('👤 نموذج بيانات الطالب الأول:', {
            id: student.id,
            name: student.name,
            firstName: student.firstName,
            fatherName: student.fatherName,
            motherName: student.motherName,
            fullName: student.name
          });
        }
      }
    }
    
    return {
      success: true,
      message: `تم جلب ${students.length} طالب بنجاح`,
      data: students,
      total: students.length
    };
    
  } catch (error) {
    console.error('Error in getStudentsDataCorrected:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء جلب بيانات الطلاب: " + error.message,
      data: []
    };
  }
}
// دالة مصححة لعرض بيانات الطلاب
// ملاحظة: دالة `renderStudentsTable` كانت تستخدم DOM ولا تنتمي لسكربت الخادم.
// احتفظ بمنطق العرض داخل ملفات HTML/JS واستدعِ دوال الخادم مثل `getStudentsDataCorrected()` عبر `google.script.run` من الواجهة.
// ملاحظة: دالة `showEditModal` كانت تحتوي منطق واجهة وتُحرك إلى ملفات HTML/JS.
// من الخادم استخدم `getStudentDataCorrected(studentId)` فقط وأعد عرض النموذج في الواجهة.
// دالة مصححة تماماً لإرسال الإنذارات
function addWarningCorrected(e) {
  try {
    console.log('📨 بدء إرسال إنذار جديد:', JSON.stringify(e));
    
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var warningsSheet = ss.getSheetByName('الانذارات');
    
    // إنشاء الورقة إذا لم تكن موجودة
    if (!warningsSheet) {
      warningsSheet = ss.insertSheet('الانذارات');
      var headers = ['الرقم الجامعي', 'اسم الطالب', 'نوع الإنذار', 'السبب', 'التفاصيل', 'التاريخ', 'تم الإرسال'];
      warningsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      warningsSheet.setFrozenRows(1);
      console.log('✅ تم إنشاء ورقة الإنذارات الجديدة');
    }
    
    // استخراج البيانات بشكل آمن
    var studentId = e.parameter ? (e.parameter.studentId || e.parameter['studentId']) : e.studentId;
    var warningType = e.parameter ? (e.parameter.warningType || e.parameter['warningType']) : e.warningType;
    var warningReason = e.parameter ? (e.parameter.warningReason || e.parameter['warningReason']) : e.warningReason;
    var warningDetails = e.parameter ? (e.parameter.warningDetails || e.parameter['warningDetails']) : e.warningDetails;
    var warningDate = e.parameter ? (e.parameter.warningDate || e.parameter['warningDate']) : e.warningDate;
    var sendEmailFlag = e.parameter ? (e.parameter.sendEmail || e.parameter['sendEmail']) : e.sendEmail;
    
    // القيم الافتراضية
    if (!warningDate) warningDate = new Date();
    if (!warningType) warningType = 'انذار';
    if (!warningReason) warningReason = 'غير محدد';
    if (!warningDetails) warningDetails = 'لا توجد تفاصيل';
    
    console.log('📝 بيانات الإنذار:', {
      studentId: studentId,
      warningType: warningType,
      warningReason: warningReason,
      warningDetails: warningDetails,
      sendEmail: sendEmailFlag
    });
    
    // جلب بيانات الطالب
    var mainSheet = ss.getSheetByName('الطلاب');
    var mainData = mainSheet.getDataRange().getValues();
    var headers = mainData[0];
    
    // البحث عن مواقع الأعمدة بشكل صحيح
    var idIndex = 0; // العمود A - الرقم الجامعي
    var firstNameIndex = 2; // العمود C - الاسم الأول
    var fatherNameIndex = 3; // العمود D - اسم الأب
    var motherNameIndex = 4; // العمود E - اسم الأم
    var emailIndex = 9; // العمود J - البريد الإلكتروني
    
    var studentName = '';
    var studentEmail = '';
    
    for (var i = 1; i < mainData.length; i++) {
      if (mainData[i][idIndex] && mainData[i][idIndex].toString().trim() === studentId.toString().trim()) {
        // بناء الاسم الثلاثي بشكل صحيح: الاسم + اسم الأب + اسم الأم
        var firstName = mainData[i][firstNameIndex] || '';
        var fatherName = mainData[i][fatherNameIndex] || '';
        var motherName = mainData[i][motherNameIndex] || '';
        
        // الاسم الكامل: الاسم + اسم الأب + اسم الأم
        studentName = firstName;
        if (fatherName) studentName += ' ' + fatherName;
        if (motherName) studentName += ' ' + motherName;
        
        studentEmail = mainData[i][emailIndex] ? mainData[i][emailIndex].toString().trim() : '';
        
        console.log('👤 الاسم المبنى:', {
          firstName: firstName,
          fatherName: fatherName,
          motherName: motherName,
          fullName: studentName
        });
        break;
      }
    }
    
    if (!studentName || studentName.trim() === '') {
      return {
        success: false,
        message: "❌ لم يتم العثور على الطالب بالرقم الجامعي: " + studentId
      };
    }
    
    console.log('👤 بيانات الطالب:', { studentName: studentName, studentEmail: studentEmail });
    
    var sendEmail = (sendEmailFlag === 'true' || sendEmailFlag === 'on' || sendEmailFlag === true);
    var emailSent = 'لا';
    
    // إرسال البريد الإلكتروني إذا طلب المستخدم ذلك
    if (sendEmail && studentEmail) {
      console.log('📧 محاولة إرسال بريد إلى:', studentEmail);
      var emailResult = sendWarningEmailCorrected(studentEmail, studentName, studentId, warningType, warningReason, warningDetails);
      emailSent = emailResult ? 'نعم' : 'فشل الإرسال';
      console.log('نتيجة الإرسال:', emailSent);
    } else if (sendEmail && !studentEmail) {
      console.log('⚠️ لا يوجد بريد إلكتروني للطالب:', studentId);
    }
    
    // إضافة الإنذار إلى الورقة
    var newWarning = [
      studentId,
      studentName.trim(), // الاسم الثلاثي الكامل
      warningType,
      warningReason,
      warningDetails,
      warningDate,
      emailSent
    ];
    
    warningsSheet.appendRow(newWarning);
    console.log('✅ تم إضافة الإنذار إلى الورقة');
    
    // تسجيل الإجراء في السجل
    var scriptProperties = PropertiesService.getScriptProperties();
    var currentUser = scriptProperties.getProperty('current_user') || 'مستخدم مجهول';
    
    var logSheet = setupLogSheet();
    var logData = [
      new Date(),
      'إضافة إنذار',
      studentId,
      studentName,
      `تم إضافة إنذار ${warningType} بسبب: ${warningReason}`,
      currentUser
    ];
    logSheet.appendRow(logData);
    
    var successMessage = "✅ تم إضافة الإنذار بنجاح";
    if (sendEmail) {
      successMessage += emailSent === 'نعم' ? " وإرسال الإشعار للطالب" : " ولكن فشل إرسال الإشعار";
    }
    
    return {
      success: true,
      message: successMessage,
      studentName: studentName,
      emailSent: emailSent
    };
    
  } catch (error) {
    console.error('❌ Error in addWarningCorrected:', error);
    return {
      success: false,
      message: "❌ حدث خطأ أثناء إضافة الإنذار: " + error.message
    };
  }
}
// دالة لعرض صفحة إنشاء الحساب
function showCreateAccountPage() {
  var template = HtmlService.createTemplateFromFile('create-account');
  return template.evaluate()
    .setTitle('إنشاء حساب طالب جديد - بوابة الطالب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// دالة التحقق من وجود الطالب
function checkStudentExists(studentId) {
  try {
    console.log('🔍 التحقق من الرقم الجامعي:', studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    
    if (!mainSheet) {
      return { exists: false, message: "ورقة الطلاب غير موجودة" };
    }
    
    const data = mainSheet.getDataRange().getValues();
    
    // البحث عن الطالب في العمود A (الرقم الجامعي)
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === studentId.toString().trim()) {
        // بناء الاسم للعرض
        const firstName = data[i][2] || '';
        const fatherName = data[i][3] || '';
        const motherName = data[i][4] || '';
        const studentName = `${firstName} ${fatherName} ${motherName}`.trim();
        
        console.log('❌ الرقم الجامعي موجود مسبقاً:', studentName);
        return {
          exists: true,
          studentId: studentId,
          studentName: studentName || 'غير معروف'
        };
      }
    }
    
    console.log('✅ الرقم الجامعي متاح');
    return { exists: false, studentId: studentId };
    
  } catch (error) {
    console.error('Error in checkStudentExists:', error);
    return { exists: false, error: error.message };
  }
}

// دالة إنشاء حساب الطالب
function createStudentAccount(formData) {
  try {
    console.log('🚀 بدء إنشاء حساب جديد:', formData.studentId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // التحقق مرة أخرى من أن الرقم الجامعي غير موجود
    const checkResult = checkStudentExists(formData.studentId);
    if (checkResult.exists) {
      return {
        success: false,
        message: "❌ الرقم الجامعي مسجل مسبقاً للطالب: " + checkResult.studentName
      };
    }
    
    // إضافة الطالب إلى ورقة الطلاب
    const mainSheet = ss.getSheetByName('الطلاب');
    const studentRow = [
      formData.studentId,           // A: الرقم الجامعي
      formData.password,            // B: كلمة السر
      formData.firstName,           // C: الاسم الأول
      formData.fatherName,          // D: اسم الأب
      formData.motherName,          // E: اسم الأم
      formData.department,          // F: القسم
      formData.phone,               // G: الهاتف
      formData.registrationType,    // H: نوع التسجيل
      formData.note,                // I: ملاحظات
      formData.email,               // J: البريد الإلكتروني
      formData.studentClass,        // K: الفئة
      '',                           // L: تاريخ آخر تغيير فئة
      new Date()                    // P: تاريخ التسجيل
    ];
    
    mainSheet.appendRow(studentRow);
    console.log('✅ تم إضافة الطالب إلى ورقة الطلاب');
    
    // إضافة الحالة الدراسية
    const statusResult = addStudentToStatusSheet(formData);
    if (!statusResult.success) {
      console.warn('⚠️ لم يتم إضافة الحالة الدراسية:', statusResult.message);
    }
    
    // إضافة الطالب إلى أوراق الطالب
    addStudentToGradeSheets(formData.studentId);
    
    // تسجيل في سجل البوابة
    const studentName = `${formData.firstName} ${formData.fatherName} ${formData.motherName}`.trim();
    logSystemAction('إنشاء حساب طالب', 
      `تم إنشاء حساب جديد للطالب ${studentName} (${formData.studentId}) - الفئة: ${formData.studentClass}`);
    
    // إرسال بريد ترحيبي إذا كان البريد صالحاً
    if (formData.email && isValidEmail(formData.email)) {
      sendWelcomeEmail(formData.email, studentName, formData.studentId, formData.password);
    }
    
    return {
      success: true,
      message: "✅ تم إنشاء الحساب بنجاح للطالب: " + studentName,
      studentId: formData.studentId,
      studentName: studentName
    };
    
  } catch (error) {
    console.error('❌ Error in createStudentAccount:', error);
    return {
      success: false,
      message: "❌ حدث خطأ أثناء إنشاء الحساب: " + error.message
    };
  }
}

// دالة إضافة الحالة الدراسية
function addStudentToStatusSheet(formData) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const statusSheet = ss.getSheetByName('الحالة_الدراسية');
    
    if (!statusSheet) {
      return { success: false, message: "ورقة الحالة الدراسية غير موجودة" };
    }
    
    const statusRow = [
      formData.studentId,      // A: الرقم الجامعي
      formData.studentStatus,  // B: الحالة الدراسية
      formData.studyYear,      // C: السنة الدراسية
      formData.statusNotes     // D: ملاحظات
    ];
    
    statusSheet.appendRow(statusRow);
    console.log('✅ تم إضافة الحالة الدراسية');
    
    return { success: true, message: "تم إضافة الحالة الدراسية" };
    
  } catch (error) {
    console.error('Error in addStudentToStatusSheet:', error);
    return { success: false, message: error.message };
  }
}

// دالة إرسال بريد ترحيبي
function sendWelcomeEmail(email, studentName, studentId, password) {
  try {
    const subject = "مرحباً بك في بوابة الطالب - المعهد التقاني لطب الأسنان";
    
    const body = `
    <div dir="rtl" style="font-family: 'Tajawal', sans-serif; max-width: 600px; margin: auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px; background: #f9f9f9;">
      <div style="text-align: center; margin-bottom: 20px;">
        <h2 style="color: #4361ee; margin-bottom: 5px;">المعهد التقاني لطب الأسنان</h2>
        <p style="color: #666; margin-top: 0;">بوابة الطالب الإلكتروني</p>
      </div>
      
      <div style="background: white; padding: 25px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.05);">
        <h3 style="color: #333; margin-top: 0; text-align: center;">مرحباً ${studentName},</h3>
        <p>تم إنشاء حسابك في بوابة الطالب الإلكتروني بنجاح.</p>
        
        <div style="background: #f5f7ff; padding: 20px; border-radius: 8px; margin: 20px 0; text-align: center;">
          <p style="margin: 0; font-weight: bold; color: #4361ee;">بيانات الدخول الخاصة بك</p>
          <hr style="border: none; border-top: 1px solid #dbeafe; margin: 15px 0;">
          <p style="margin: 8px 0;"><strong>الرقم الجامعي:</strong> ${studentId}</p>
          <p style="margin: 8px 0;"><strong>كلمة السر:</strong> ${password}</p>
          <p style="margin: 8px 0;"><strong>رابط البوابة:</strong> <a href="${ScriptApp.getService().getUrl()}">${ScriptApp.getService().getUrl()}</a></p>
        </div>
        
        <div style="background: #fff5f5; padding: 15px; border-radius: 8px; margin: 20px 0; border-left: 4px solid #ff4757;">
          <p style="margin: 0; color: #ff4757; font-weight: bold;">⚠️ أهمية الأمان</p>
          <p style="margin: 10px 0 0 0; font-size: 14px; color: #666;">
            لا تشارك بيانات الدخول الخاصة بك مع任何人. فريق الدعم لن يطلب منك كلمة السر أبداً.
          </p>
        </div>
        
        <p style="text-align: center; color: #666; margin-top: 30px;">
          نتمنى لك عاماً دراسياً موفقاً ومثمراً
        </p>
      </div>
      
      <div style="margin-top: 30px; padding-top: 15px; border-top: 1px solid #eee; text-align: center;">
        <p style="font-size: 12px; color: #999;">هذه رسالة تلقائية، يرجى عدم الرد عليها.</p>
        <p style="font-size: 12px; color: #999;">© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان</p>
      </div>
    </div>
    `;
    
    MailApp.sendEmail({
      to: email,
      subject: subject,
      htmlBody: body
    });
    
    console.log('✅ تم إرسال البريد الترحيبي');
    return true;
    
  } catch (error) {
    console.error('❌ Error sending welcome email:', error);
    return false;
  }
}

// دالة مساعدة للتحقق من صحة البريد الإلكتروني
function isValidEmail(email) {
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email);
}
// دالة محسنة لحفظ نتائج الاختبار مع الفئة والإجابات التفصيلية
function submitExamResults(resultData) {
  try {
    console.log('💾 بدء حفظ نتائج الاختبار:', resultData);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // إنشاء الأوراق إذا لم تكن موجودة
    initializeExamSheets();
    
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    const examsSheet = ss.getSheetByName('الاختبارات');
    
    // إنشاء معرف فريد للنتيجة
    const resultId = Utilities.getUuid();
    
    // جلب بيانات الاختبار
    const examsData = examsSheet.getDataRange().getValues();
    const examHeaders = examsData[0];
    const idIndex = findColumnIndex(examHeaders, ['معرف_الاختبار', 'معرف']);
    
    let examName = '';
    let examSubject = '';
    let totalScore = 0;
    
    for (let i = 1; i < examsData.length; i++) {
      if (examsData[i][idIndex] == resultData.examId) {
        examName = examsData[i][findColumnIndex(examHeaders, ['اسم_الاختبار', 'اسم'])] || 'غير معروف';
        examSubject = examsData[i][findColumnIndex(examHeaders, ['المادة'])] || 'غير معروف';
        totalScore = examsData[i][findColumnIndex(examHeaders, ['الدرجة_النهائية', 'الدرجة'])] || 0;
        break;
      }
    }
    
    // جلب بيانات الطالب مع الاسم الثلاثي والفئة
    const studentData = getStudentDataCorrected(resultData.studentId);
    const studentName = studentData.name || 'غير معروف';
    const studentClass = studentData.studentClass || 'غير محدد';
    const studentFullName = studentData.name || 'غير معروف'; // الاسم الثلاثي
    
    console.log('👤 بيانات الطالب المحفوظة:', {
      studentId: resultData.studentId,
      studentName: studentName,
      studentClass: studentClass,
      studentFullName: studentFullName
    });
    
    // تحليل الإجابات التفصيلية
    const detailedAnswers = analyzeDetailedAnswers(resultData.answers, resultData.examId);
    
    // إضافة النتيجة إلى الورقة مع الأعمدة الجديدة
    const resultRow = [
      resultId,                    // A: معرف النتيجة
      resultData.studentId,        // B: الرقم الجامعي
      resultData.examId,           // C: معرف الاختبار
      examName,                    // D: اسم الاختبار
      resultData.score,            // E: الدرجة
      totalScore,                  // F: الدرجة النهائية
      new Date(),                  // G: تاريخ الإجراء
      resultData.timeSpent,        // H: الوقت المستغرق
      JSON.stringify(resultData.answers), // I: الإجابات (JSON)
      examSubject,                 // J: المادة
      studentFullName,             // K: الاسم الثلاثي للطالب
      studentClass,                // L: الفئة الدراسية (جديد)
      JSON.stringify(detailedAnswers), // M: الإجابات التفصيلية (جديد)
      resultData.warningCount || 0, // N: عدد التحذيرات (جديد)
      resultData.terminated || false // O: إنهاء قسري (جديد)
    ];
    
    console.log('📝 بيانات النتيجة المحفوظة:', resultRow);
    
    resultsSheet.appendRow(resultRow);
    
    // تسجيل في سجل البوابة
    logSystemAction('إجراء اختبار', 
      `أجرى الطالب ${studentFullName} (${resultData.studentId}) - الفئة ${studentClass} اختبار ${examName} وحصل على ${resultData.score}/${totalScore}`);
    
    return {
      success: true,
      message: "تم حفظ النتيجة بنجاح",
      studentName: studentFullName,
      studentClass: studentClass,
      detailedAnswers: detailedAnswers
    };
    
  } catch (error) {
    console.error('❌ Error in submitExamResults:', error);
    return {
      success: false,
      message: "حدث خطأ أثناء حفظ النتيجة: " + error.message
    };
  }
}

// دالة لتحليل الإجابات التفصيلية
function analyzeDetailedAnswers(answers, examId) {
  try {
    console.log('🔍 تحليل الإجابات التفصيلية للاختبار:', examId);
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const questionsSheet = ss.getSheetByName('أسئلة_الاختبارات');
    
    if (!questionsSheet) {
      throw new Error("ورقة الأسئلة غير موجودة");
    }
    
    // جلب أسئلة الاختبار
    const questionsData = questionsSheet.getDataRange().getValues();
    const headers = questionsData[0];
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 0;
    const textIndex = headers.indexOf('نص_السؤال') || 2;
    const optionsIndex = headers.indexOf('الخيارات') || 3;
    const correctIndex = headers.indexOf('الإجابة_الصحيحة') || 4;
    const pointsIndex = headers.indexOf('النقاط') || 5;
    
    const detailedAnalysis = {
      totalQuestions: 0,
      answeredQuestions: 0,
      correctAnswers: 0,
      score: 0,
      totalScore: 0,
      questions: []
    };
    
    let questionNumber = 0;
    
    // تحليل كل سؤال
    for (let i = 1; i < questionsData.length; i++) {
      if (questionsData[i][examIdIndex] == examId) {
        questionNumber++;
        const questionText = questionsData[i][textIndex] || 'بدون نص';
        const options = questionsData[i][optionsIndex] ? questionsData[i][optionsIndex].split('|') : [];
        const correctAnswer = parseInt(questionsData[i][correctIndex]) || 0;
        const points = parseInt(questionsData[i][pointsIndex]) || 1;
        
        const studentAnswer = answers[questionNumber - 1];
        const isAnswered = studentAnswer !== undefined && studentAnswer !== null;
        const isCorrect = isAnswered && studentAnswer === correctAnswer;
        
        const questionAnalysis = {
          questionNumber: questionNumber,
          questionText: questionText,
          options: options,
          correctAnswer: correctAnswer,
          studentAnswer: isAnswered ? studentAnswer : -1,
          isCorrect: isCorrect,
          points: points,
          earnedPoints: isCorrect ? points : 0,
          isAnswered: isAnswered,
          answerStatus: isAnswered ? (isCorrect ? 'صحيح' : 'خطأ') : 'لم يتم الإجابة'
        };
        
        detailedAnalysis.questions.push(questionAnalysis);
        detailedAnalysis.totalQuestions++;
        detailedAnalysis.totalScore += points;
        
        if (isAnswered) {
          detailedAnalysis.answeredQuestions++;
          if (isCorrect) {
            detailedAnalysis.correctAnswers++;
            detailedAnalysis.score += points;
          }
        }
      }
    }
    
    // حساب النسب المئوية
    detailedAnalysis.percentage = detailedAnalysis.totalScore > 0 ? 
      ((detailedAnalysis.score / detailedAnalysis.totalScore) * 100).toFixed(1) : 0;
    detailedAnalysis.accuracy = detailedAnalysis.answeredQuestions > 0 ?
      ((detailedAnalysis.correctAnswers / detailedAnalysis.answeredQuestions) * 100).toFixed(1) : 0;
    
    console.log('📊 التحليل التفصيلي:', detailedAnalysis);
    return detailedAnalysis;
    
  } catch (error) {
    console.error('❌ Error in analyzeDetailedAnswers:', error);
    return {
      error: error.message,
      totalQuestions: 0,
      answeredQuestions: 0,
      correctAnswers: 0,
      score: 0,
      totalScore: 0,
      questions: []
    };
  }
}

// دالة محسنة لجلب بيانات الطالب مع الفئة
function getStudentDataCorrected(studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const mainSheet = ss.getSheetByName('الطلاب');
    const data = mainSheet.getDataRange().getValues();
    
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == studentId) {
        // بناء الاسم الثلاثي
        const firstName = data[i][2] || '';
        const fatherName = data[i][3] || '';
        const motherName = data[i][4] || '';
        const fullName = `${firstName} ${fatherName} ${motherName}`.trim();
        
        return {
          id: data[i][0],
          name: fullName,
          firstName: firstName,
          fatherName: fatherName,
          motherName: motherName,
          studentClass: data[i][10] || '', // العمود K - الفئة
          email: data[i][9] || '',
          department: data[i][5] || ''
        };
      }
    }
    throw new Error('لم يتم العثور على الطالب');
  } catch (error) {
    console.error('Error in getStudentDataCorrected:', error);
    throw error;
  }
}

// دالة لإنشاء تقرير مفصل للاختبار
function generateDetailedExamReport(examId, studentId) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!resultsSheet) {
      return { success: false, message: "ورقة النتائج غير موجودة" };
    }
    
    const resultsData = resultsSheet.getDataRange().getValues();
    const headers = resultsData[0];
    
    // البحث عن مواقع الأعمدة
    const studentIdIndex = headers.indexOf('الرقم_الجامعي') || 1;
    const examIdIndex = headers.indexOf('معرف_الاختبار') || 2;
    const detailedAnswersIndex = headers.indexOf('الإجابات_التفصيلية') || 12;
    const classIndex = headers.indexOf('الفئة_الدراسية') || 11;
    
    // البحث عن نتيجة الطالب
    for (let i = 1; i < resultsData.length; i++) {
      if (resultsData[i][studentIdIndex] == studentId && resultsData[i][examIdIndex] == examId) {
        const detailedAnswers = JSON.parse(resultsData[i][detailedAnswersIndex] || '{}');
        const studentClass = resultsData[i][classIndex] || 'غير محدد';
        
        return {
          success: true,
          studentClass: studentClass,
          detailedAnswers: detailedAnswers,
          rawData: resultsData[i]
        };
      }
    }
    
    return { success: false, message: "لم يتم العثور على النتيجة" };
    
  } catch (error) {
    console.error('Error in generateDetailedExamReport:', error);
    return { success: false, message: error.message };
  }
}
// تحديث دالة إنشاء ورقة النتائج
function updateResultsSheetStructure() {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    const resultsSheet = ss.getSheetByName('نتائج_الاختبارات');
    
    if (!resultsSheet) {
      return { success: false, message: "ورقة النتائج غير موجودة" };
    }
    
    // العناوين المحدثة
    const updatedHeaders = [
      'معرف_النتيجة',           // A
      'الرقم_الجامعي',          // B
      'معرف_الاختبار',          // C
      'اسم_الاختبار',           // D
      'الدرجة',                 // E
      'الدرجة_النهائية',        // F
      'تاريخ_الإجراء',          // G
      'الوقت_المستغرق',         // H
      'الإجابات',               // I (JSON)
      'المادة',                 // J
      'اسم_الطالب',             // K
      'الفئة_الدراسية',         // L (جديد)
      'الإجابات_التفصيلية',     // M (جديد - JSON مفصل)
      'عدد_التحذيرات',          // N (جديد)
      'إنهاء_قسري'             // O (جديد)
    ];
    
    // تحديث العناوين إذا كانت مختلفة
    const currentHeaders = resultsSheet.getRange(1, 1, 1, resultsSheet.getLastColumn()).getValues()[0];
    
    if (JSON.stringify(currentHeaders) !== JSON.stringify(updatedHeaders)) {
      resultsSheet.getRange(1, 1, 1, updatedHeaders.length).setValues([updatedHeaders]);
      console.log('✅ تم تحديث هيكل ورقة النتائج');
    }
    
    return { success: true, message: "هيكل الورقة محدث" };
    
  } catch (error) {
    console.error('Error in updateResultsSheetStructure:', error);
    return { success: false, message: error.message };
  }
}
// دالة محسنة ومضمونة لإرسال نتائج الاختبار بالبريد
function sendExamResultEmail(studentId, examId, score, totalScore) {
  try {
    console.log('📧 بدء إرسال نتيجة الاختبار:', { studentId, examId, score, totalScore });
    
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    
    // جلب بيانات الطالب
    const studentData = getStudentDataCorrected(studentId);
    const studentEmail = studentData.email;
    const studentName = studentData.name;
    
    if (!studentEmail) {
      console.log('⚠️ لا يوجد بريد إلكتروني للطالب:', studentId);
      return {
        success: false,
        message: "لا يوجد بريد إلكتروني مسجل للطالب"
      };
    }
    
    // تنظيف البريد الإلكتروني
    const cleanEmail = studentEmail.toString().trim().toLowerCase();
    
    if (!isValidEmail(cleanEmail)) {
      console.log('❌ البريد الإلكتروني غير صالح:', cleanEmail);
      return {
        success: false,
        message: "البريد الإلكتروني غير صالح"
      };
    }
    
    // جلب بيانات الاختبار
    const examsSheet = ss.getSheetByName('الاختبارات');
    const examsData = examsSheet.getDataRange().getValues();
    const headers = examsData[0];
    
    const idIndex = findColumnIndex(headers, ['معرف_الاختبار', 'معرف']);
    const nameIndex = findColumnIndex(headers, ['اسم_الاختبار', 'اسم']);
    const subjectIndex = findColumnIndex(headers, ['المادة']);
    
    let examName = 'اختبار';
    let examSubject = 'غير محدد';
    
    for (let i = 1; i < examsData.length; i++) {
      if (examsData[i][idIndex] == examId) {
        examName = examsData[i][nameIndex] || 'اختبار';
        examSubject = examsData[i][subjectIndex] || 'غير محدد';
        break;
      }
    }
    
    // حساب النسبة المئوية
    const percentage = totalScore > 0 ? ((score / totalScore) * 100).toFixed(1) : 0;
    
    // تحديد حالة النتيجة
    let resultStatus = 'مقبول';
    let statusColor = '#27ae60';
    
    if (percentage >= 90) {
      resultStatus = 'مكتمل';
      statusColor = '#2ecc71';
    } else if (percentage >= 80) {
      resultStatus = 'مكتمل ';
      statusColor = '#3498db';
    } else if (percentage >= 70) {
      resultStatus = 'مكتمل';
      statusColor = '#f39c12';
    } else if (percentage >= 60) {
      resultStatus = 'مكتمل';
      statusColor = '#e67e22';
    } else {
      resultStatus = 'مكتمل';
      statusColor = '#e74c3c';
    }
    
    // إنشاء محتوى البريد الإلكتروني
    const subject = `نتيجة اختبار ${examName} - المعهد التقاني لطب الأسنان`;
    
    const body = `
    <!DOCTYPE html>
    <html dir="rtl" lang="ar">
    <head>
        <meta charset="UTF-8">
        <style>
            body {
                font-family: 'Tajawal', 'Segoe UI', Arial, sans-serif;
                background: #f8f9fa;
                margin: 0;
                padding: 20px;
                color: #2c3e50;
            }
            .container {
                max-width: 600px;
                margin: 0 auto;
                background: white;
                border-radius: 20px;
                box-shadow: 0 10px 30px rgba(0,0,0,0.1);
                overflow: hidden;
                border: 2px solid #daa520;
            }
            .header {
                background: linear-gradient(135deg, #daa520 0%, #b8860b 100%);
                color: white;
                padding: 25px;
                text-align: center;
            }
            .content {
                padding: 30px;
            }
            .result-card {
                background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
                border-radius: 15px;
                padding: 25px;
                text-align: center;
                margin: 20px 0;
                border: 2px solid #e9ecef;
            }
            .score {
                font-size: 3rem;
                font-weight: bold;
                color: #daa520;
                margin: 15px 0;
            }
            .status-badge {
                display: inline-block;
                padding: 8px 20px;
                border-radius: 25px;
                color: white;
                font-weight: bold;
                margin: 10px 0;
            }
            .info-grid {
                display: grid;
                grid-template-columns: 1fr 1fr;
                gap: 15px;
                margin: 20px 0;
            }
            .info-item {
                background: white;
                padding: 15px;
                border-radius: 10px;
                border: 1px solid #e9ecef;
            }
            .footer {
                background: #2c3e50;
                color: white;
                padding: 20px;
                text-align: center;
                font-size: 0.9rem;
            }
            @media (max-width: 600px) {
                .info-grid {
                    grid-template-columns: 1fr;
                }
            }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>المعهد التقاني لطب الأسنان</h1>
                <p>نتيجة الاختبار الإلكتروني</p>
            </div>
            
            <div class="content">
                <h2 style="text-align: center; color: #2c3e50; margin-bottom: 20px;">${examName}</h2>
                
                <div class="result-card">
                    <div class="score">${score}/${totalScore}</div>
                    <div style="font-size: 1.3rem; color: #4361ee; font-weight: bold; margin: 10px 0;">
                        النسبة: ${percentage}%
                    </div>
                    <div class="status-badge" style="background: ${statusColor};">
                        ${resultStatus}
                    </div>
                </div>
                
                <div class="info-grid">
                    <div class="info-item">
                        <strong> اسم الطالب</strong><br>
                        ${studentName}
                    </div>

                    <div class="info-item">
                        <strong> الرقم الجامعي</strong><br>
                        ${studentId}
                    </div>

                    <div class="info-item">
                        <strong> المادة</strong><br>
                        ${examSubject}
                    </div>

                    <div class="info-item">
                        <strong> تاريخ الاختبار</strong><br>
                        ${new Date().toLocaleDateString('ar-EG')}
                    </div>
                </div>
                
                <div style="background: #fff5f5; padding: 20px; border-radius: 10px; border-right: 4px solid #ff4757; margin: 25px 0;">
                    <h4 style="color: #ff4757; margin-top: 0;"> معلومات هامة</h4>
                    <ul style="color: #666; line-height: 1.8; text-align: right; padding-right: 15px;">
                        <li>لا يمكن إعادة تقديم هذا الاختبار مرة أخرى</li>
                        <li>في حال وجود أي اعتراض على النتيجة، يرجى مراجعة إدارة المعهد خلال 3 أيام عمل</li>
                        <li>لن يتم قبول أي اعتراض بعد المدة المحددة</li>
                    </ul>
                </div>
                
                <p style="text-align: center; color: #666; font-size: 1.1rem; margin-top: 30px;">
                    نتمنى لك التوفيق والنجاح الدائم
                </p>
            </div>
            
            <div class="footer">
                <p>هذه رسالة تلقائية، يرجى عدم الرد عليها</p>
                <p>© ${new Date().getFullYear()} المعهد التقاني لطب الأسنان - جميع الحقوق محفوظة</p>
            </div>
        </div>
    </body>
    </html>
    `;
    
    const plainTextBody = `
نتيجة الاختبار - المعهد التقاني لطب الأسنان

الاختبار: ${examName}
الطالب: ${studentName}
الرقم الجامعي: ${studentId}
المادة: ${examSubject}
النتيجة: ${score}/${totalScore}
النسبة: ${percentage}%
الحالة: ${resultStatus}
التاريخ: ${new Date().toLocaleDateString('ar-EG')}

معلومات هامة:
• لا يمكن إعادة تقديم هذا الاختبار مرة أخرى
• في حال وجود أي اعتراض على النتيجة، يرجى مراجعة إدارة المعهد خلال 3 أيام عمل
• لن يتم قبول أي اعتراض بعد المدة المحددة

هذه رسالة تلقائية، يرجى عدم الرد عليها.
    `;
    
    // المحاولة الأولى: استخدام MailApp
    try {
      console.log('🔄 المحاولة 1: إرسال عبر MailApp...');
      MailApp.sendEmail({
        to: cleanEmail,
        subject: subject,
        htmlBody: body,
        body: plainTextBody
      });
      console.log('✅ تم إرسال البريد الإلكتروني بنجاح عبر MailApp');
      
      // تسجيل في سجل البوابة
      logSystemAction('إرسال نتيجة اختبار', 
        `تم إرسال نتيجة اختبار ${examName} للطالب ${studentName} (${studentId}) - النتيجة: ${score}/${totalScore}`);
      
      return {
        success: true,
        message: "تم إرسال النتيجة إلى البريد الإلكتروني بنجاح"
      };
      
    } catch (mailError) {
      console.warn('⚠️ فشل الإرسال عبر MailApp:', mailError.toString());
      
      // المحاولة الثانية: استخدام GmailApp
      try {
        console.log('🔄 المحاولة 2: إرسال عبر GmailApp...');
        GmailApp.sendEmail(cleanEmail, subject, plainTextBody, {
          htmlBody: body,
          name: "بوابة الاختبارات - المعهد التقاني لطب الأسنان"
        });
        console.log('✅ تم إرسال البريد الإلكتروني بنجاح عبر GmailApp');
        
        return {
          success: true,
          message: "تم إرسال النتيجة إلى البريد الإلكتروني بنجاح"
        };
        
      } catch (gmailError) {
        console.error('❌ فشل الإرسال عبر GmailApp:', gmailError.toString());
        
        // المحاولة الثالثة: إرسال نصي فقط
        try {
          console.log('🔄 المحاولة 3: إرسال نصي فقط...');
          MailApp.sendEmail(cleanEmail, subject, plainTextBody);
          console.log('✅ تم إرسال البريد الإلكتروني بنجاح (نسخة نصية فقط)');
          
          return {
            success: true,
            message: "تم إرسال النتيجة إلى البريد الإلكتروني بنجاح"
          };
          
        } catch (simpleError) {
          console.error('❌ فشل جميع محاولات الإرسال:', simpleError.toString());
          
          // المحاولة الرابعة: حفظ في سجل للعرض لاحقاً
          try {
            console.log('🔄 المحاولة 4: حفظ في السجل...');
            saveEmailToLog(studentId, examId, score, totalScore, studentName, examName);
            
            return {
              success: true,
              message: "تم حفظ النتيجة في السجل، سيتم إرسالها لاحقاً"
            };
            
          } catch (logError) {
            console.error('❌ فشل في حفظ السجل:', logError.toString());
            
            return {
              success: false,
              message: "لم نتمكن من إرسال البريد الإلكتروني، لكن النتيجة تم حفظها بنجاح"
            };
          }
        }
      }
    }
    
  } catch (error) {
    console.error('❌ خطأ غير متوقع في sendExamResultEmail:', error.toString());
    return {
      success: false,
      message: "حدث خطأ غير متوقع أثناء إرسال البريد: " + error.message
    };
  }
}

// دالة لحفظ البريد في السجل للعرض لاحقاً
function saveEmailToLog(studentId, examId, score, totalScore, studentName, examName) {
  try {
    const ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    let logSheet = ss.getSheetByName('سجل_الرسائل');
    
    if (!logSheet) {
      logSheet = ss.insertSheet('سجل_الرسائل');
      const headers = ['التاريخ', 'الطالب', 'الرقم الجامعي', 'الاختبار', 'النتيجة', 'الحالة'];
      logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    
    const logData = [
      new Date(),
      studentName,
      studentId,
      examName,
      `${score}/${totalScore}`,
      'بانتظار الإرسال'
    ];
    
    logSheet.appendRow(logData);
    
    console.log('✅ تم حفظ البريد في السجل');
    
  } catch (error) {
    console.error('Error saving email to log:', error);
    throw error;
  }
}
// دالة محسنة للتحقق من صحة البريد الإلكتروني
function isValidEmail(email) {
  if (!email || typeof email !== 'string') return false;
  
  const cleanEmail = email.trim().toLowerCase();
  
  // النمط الأساسي للبريد الإلكتروني
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  
  // قائمة بالنطاقات المقبولة
  const allowedDomains = [
    'gmail.com', 'yahoo.com', 'hotmail.com', 'outlook.com',
    'aol.com', 'icloud.com', 'protonmail.com', 'yandex.com',
    'edu.sy', 'gmail.co', 'yahoo.co', 'hotmail.co'
  ];
  
  if (!emailRegex.test(cleanEmail)) {
    return false;
  }
  
  // التحقق من النطاق
  const domain = cleanEmail.split('@')[1];
  return allowedDomains.some(allowed => domain.includes(allowed));
}

// ---------------------- Grade Entry Server APIs ----------------------
function getCurrentUser() {
  try {
    var scriptProperties = PropertiesService.getScriptProperties();
    return scriptProperties.getProperty('current_user') || 'المشرف';
  } catch (e) {
    console.error('Error in getCurrentUser:', e);
    return 'المشرف';
  }
}

function getGradeEntryData(semester, classGroup, gradeType) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var sheetName = (gradeType === 'coursework') ? 'أعمال_السنة' : (gradeType === 'practical') ? 'العملي' : 'النظري';

    var gradeSheet = ss.getSheetByName(sheetName);
    if (!gradeSheet) {
      return { success: false, message: 'ورقة العلامات غير موجودة: ' + sheetName };
    }

    var data = gradeSheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, subjects: [], students: [], grades: {} };
    }

    // الصف الأول يحوي عناوين المواد (العمود A = studentId)
    var headers = data[0];
    var subjects = [];
    for (var c = 1; c < headers.length; c++) {
      subjects.push({ name: headers[c] || ('مادة ' + c), code: '' });
    }

    var students = [];
    var gradesMap = {};
    for (var r = 1; r < data.length; r++) {
      var row = data[r];
      var studentId = row[0] ? row[0].toString() : '';
      if (!studentId) continue;

      // جلب اسم الطالب من ورقة الطلاب إذا كانت موجودة
      var studentName = '';
      try {
        var mainSheet = ss.getSheetByName('الطلاب');
        if (mainSheet) {
          var mainData = mainSheet.getDataRange().getValues();
          for (var i = 1; i < mainData.length; i++) {
            if (mainData[i][0] && mainData[i][0].toString() === studentId) {
              studentName = mainData[i][2] || (mainData[i][1] || '');
              break;
            }
          }
        }
      } catch (e) { /* ignore */ }

      students.push({ id: studentId, name: studentName || ('طالب ' + studentId) });

      // جمع الدرجات في مصفوفة
      var rowGrades = [];
      for (var c2 = 1; c2 < headers.length; c2++) {
        rowGrades.push(row[c2] === '' ? null : row[c2]);
      }
      gradesMap[studentId] = rowGrades;
    }

    return { success: true, subjects: subjects, students: students, grades: gradesMap };
  } catch (error) {
    console.error('Error in getGradeEntryData:', error);
    return { success: false, message: error.message };
  }
}

function saveGradeEntryData(payload) {
  try {
    var semester = payload.semester;
    var classGroup = payload.class;
    var gradeType = payload.gradeType;
    var grades = payload.grades || {};

    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var sheetName = (gradeType === 'coursework') ? 'أعمال_السنة' : (gradeType === 'practical') ? 'العملي' : 'النظري';
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { success: false, message: 'ورقة العلامات غير موجودة' };

    var data = sheet.getDataRange().getValues();
    var headers = data[0] || [];

    // بناء خريطة من studentId -> صف
    var rowIndexMap = {};
    for (var r = 1; r < data.length; r++) {
      var sid = data[r][0] ? data[r][0].toString() : '';
      if (sid) rowIndexMap[sid] = r + 1; // getRange uses 1-based
    }

    // تحديث أو إضافة صفوف جديدة
    for (var sidKey in grades) {
      var rowGrades = grades[sidKey] || [];
      var rowNum = rowIndexMap[sidKey];
      if (rowNum) {
        // تأكد من طول الأعمدة
        var values = [];
        for (var c = 0; c < rowGrades.length; c++) values.push(rowGrades[c] === null ? '' : rowGrades[c]);
        sheet.getRange(rowNum, 2, 1, values.length).setValues([values]);
      } else {
        // إضافة صف جديد
        var newRow = [sidKey];
        for (var c2 = 0; c2 < (headers.length - 1); c2++) {
          newRow.push(rowGrades[c2] === null ? '' : rowGrades[c2]);
        }
        sheet.appendRow(newRow);
      }
    }

    return { success: true, message: 'تم حفظ العلامات بنجاح' };
  } catch (error) {
    console.error('Error in saveGradeEntryData:', error);
    return { success: false, message: error.message };
  }
}

function exportGradeEntryExcel(semester, classGroup, gradeType) {
  try {
    var ss = SpreadsheetApp.openById('1ZHtabOGIPBnaaxuslPnsryfJW_rEhz2-4oQjAHS8l4k');
    var url = ss.getUrl().replace(/edit$/, 'export?format=xlsx');
    return { success: true, url: url };
  } catch (error) {
    console.error('Error in exportGradeEntryExcel:', error);
    return { success: false, message: error.message };
  }
}