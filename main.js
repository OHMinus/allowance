function myFunction() {
  SendLastMonthMail()
  CreateNewMonth()
}

/**
 * 今月分の仕送りDBのスプレッドシートを作成します
 */
function CreateNewMonth(){
  const props = PropertiesService.getScriptProperties();
  //新月用のシートの生成
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const date = new Date();
  var sheetTarget = ss.getSheetByName("テンプレート");
  var sheetNew = sheetTarget.copyTo(ss);
  var foodExpense = calculateMonthlyFoodExpense();
  sheetNew.setName(Utilities.formatDate( date, 'Asia/Tokyo', 'yyyyMM'));
  sheetNew.getRange("B1").setValue(Utilities.formatDate( date, 'Asia/Tokyo', 'MM月分'));
  sheetNew.getRange("A3").setValue(Utilities.formatDate( date, 'Asia/Tokyo', 'MM月食費'));
  sheetNew.getRange("B3").setValue(foodExpense);
  sheetNew.getRange("A4").setValue(Utilities.formatDate( date, 'Asia/Tokyo', 'MM月お小遣い'));
  sheetNew.getRange("B4").setValue(props.getProperty('BaseIncome'));
}

/**
 * 先月分の仕送り申請のメールを出します
 */
function SendLastMonthMail(){
  //諸々のデータを取得
  const date = new Date();
  const last_month = new Date(date.getFullYear(), date.getMonth()-1, date.getDate());
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(Utilities.formatDate( last_month, 'Asia/Tokyo', 'yyyyMM'));
  const values = sheet.getDataRange().getValues();
  
  //合計金額の算出＋メール本文作成
  var text = "先月使ったお小遣いがこんな感じです。振り込みよろしくお願いします。"; //メール本文
  var total = 0; //合計金額
  values.forEach((e)=>{
    if(typeof e[1] === "number"){
      total += e[1];
      text += "\n"
      text += (String(e[0]) +":￥" + e[1].toLocaleString());
    }
  });
  text += ("\n合計:￥" + total.toLocaleString());

  //メールの送信
  const title = Utilities.formatDate( last_month, 'Asia/Tokyo', 'yyyy年MM月分のお小遣いについて');
  MailApp.sendEmail({
    to: "nagashima3111@gmail.com",
    cc: "takumokumoku@gmail.com",
    subject: title,
    body:text,
  });

  //使えなくする
  sheet.protect();
}

/**
 * 指定した期間内の土日と祝日の数をカウントします。
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @return {Object} カウント結果
 */
function getWeekendAndHolidayCount(startDate, endDate) {
  const start = new Date(startDate.getTime());
  start.setHours(0, 0, 0, 0);
  const end = new Date(endDate.getTime());
  end.setHours(23, 59, 59, 999);

  const calendarId = 'ja.japanese.official#holiday@group.v.calendar.google.com';
  const holidayCalendar = CalendarApp.getCalendarById(calendarId);
  
  const holidaySet = new Set();
  if (holidayCalendar) {
    const events = holidayCalendar.getEvents(start, end);
    events.forEach(event => {
      // 祝日の日付を 'YYYY-MM-DD' 形式の文字列にしてセットに格納（重複排除のため）
      const dateStr = Utilities.formatDate(event.getStartTime(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      holidaySet.add(dateStr);
    });
  }

  let weekendCount = 0;
  let weekdayHolidayCount = 0;
  let holidayOnWeekendCount = 0;
  // 3. 開始日から終了日まで1日ずつループ処理
  let current = new Date(start.getTime());
  while (current <= end) {
    const day = current.getDay(); // 0: 日曜日, 6: 土曜日
    const dateStr = Utilities.formatDate(current, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    const isWeekend = (day === 0 || day === 6);
    const isHoliday = holidaySet.has(dateStr);

    if (isWeekend) {
      weekendCount++;
      if (isHoliday) {
        holidayOnWeekendCount++;
      }
    } else if (isHoliday) {
      weekdayHolidayCount++;
    }

    // 次の日に進める
    current.setDate(current.getDate() + 1);
  }

  // 4. 結果をオブジェクトで返す
  return {
    totalWeekends: weekendCount,             // 土日の総数
    weekdayHolidays: weekdayHolidayCount,     // 平日の祝日の数
    holidayOnWeekends: holidayOnWeekendCount, // 土日と重なった祝日の数
    totalHolidays: holidaySet.size,          // 祝日の総数
    totalAllHolidays: weekendCount + weekdayHolidayCount // 重複を排除した「すべての休み」の合計
  };
}

/**
 * おおよその食費を概算します
 */
function calculateMonthlyFoodExpense() {
  const props = PropertiesService.getScriptProperties();
  const WeekDayPrice = props.getProperty('WeekDayPrice');
  const HolidayPrice = props.getProperty('HolidayPrice');

  const date = new Date(); 
  const startOfMonth = new Date(date.getFullYear(), date.getMonth(), 1);
  const endOfMonth = new Date(date.getFullYear(), date.getMonth() + 1, 0);
  const totalDaysInMonth = endOfMonth.getDate();
  const holidayData = getWeekendAndHolidayCount(startOfMonth, endOfMonth);
  const totalHolidays = holidayData.totalAllHolidays; 
  const totalWeekdays = totalDaysInMonth - totalHolidays;

  const totalFoodExpense = (totalWeekdays * WeekDayPrice) + (totalHolidays * HolidayPrice);


  return totalFoodExpense;
}
