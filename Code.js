function collectAllFestivals() {
  const baseUrl =
    "https://www.mcst.go.kr/site/s_culture/festival/festivalList.jsp";

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("festa");

  if (!sheet) {
    Logger.log("festa 시트를 찾을 수 없습니다.");
    return;
  }

  // HTML 가져오기
  function fetchHtml(page) {
    const url = baseUrl + "?pCurrentPage=" + page;

    const response = UrlFetchApp.fetch(url, {
      headers: { "User-Agent": "Mozilla/5.0" },
    });

    return response.getContentText();
  }

  // HTML 태그와 특수문자 정리
  function cleanText(text) {
    return text
      .replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/&quot;/g, '"')
      .replace(/&#39;/g, "'")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/\s+/g, " ")
      .trim();
  }

  // 기간, 장소, 문의 추출
  function extractField(html, label) {
    const regex = new RegExp(
      "<strong>\\s*" + label + "\\s*</strong>\\s*:\\s*([^<]*)",
    );

    const match = html.match(regex);
    return match ? cleanText(match[1]) : "";
  }

  Logger.log("===== 전국 축제 수집 시작 =====");

  // 마지막 페이지 확인
  const firstHtml = fetchHtml(1);

  const pageNumbers = [...firstHtml.matchAll(/pCurrentPage=(\d+)/g)].map(
    (match) => Number(match[1]),
  );

  const lastPage = pageNumbers.length > 0 ? Math.max(...pageNumbers) : 1;

  Logger.log("확인된 마지막 페이지: " + lastPage);

  const allFestivals = [];

  // 모든 페이지 수집
  for (let page = 1; page <= lastPage; page++) {
    Logger.log("===== " + page + "페이지 수집 =====");

    const html = page === 1 ? firstHtml : fetchHtml(page);

    const cardRegex = /<a href="festivalView\.jsp[^"]*"[\s\S]*?<\/a>/g;
    const cards = html.match(cardRegex) || [];

    let pageCount = 0;

    cards.forEach((card) => {
      const nameMatch = card.match(/class="sub-tit">([\s\S]*?)<\/p>/);

      if (!nameMatch) return;

      const descriptionMatch = card.match(/class="sub-text">([\s\S]*?)<\/div>/);

      const imageMatch = card.match(/<img[^>]+src=["']([^"']+)["']/);

      const name = cleanText(nameMatch[1]);

      const description = descriptionMatch
        ? cleanText(descriptionMatch[1])
        : "";

      const period = extractField(card, "기간");
      const location = extractField(card, "장소");
      const contact = extractField(card, "문의");

      let imageUrl = imageMatch ? imageMatch[1] : "";

      if (imageUrl && imageUrl.startsWith("/")) {
        imageUrl = "https://www.mcst.go.kr" + imageUrl;
      }

      allFestivals.push([
        name,
        period,
        location,
        contact,
        description,
        imageUrl,
      ]);

      pageCount++;
    });

    Logger.log(page + "페이지 수집 결과: " + pageCount + "개");

    Utilities.sleep(200);
  }

  // 제목 행 설정
  sheet
    .getRange(1, 1, 1, 6)
    .setValues([["축제명", "기간", "장소", "문의", "설명", "이미지 URL"]]);

  // 기존 데이터 삭제
  const lastRow = sheet.getLastRow();

  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 6).clearContent();
  }

  // 새 데이터 저장
  if (allFestivals.length > 0) {
    sheet.getRange(2, 1, allFestivals.length, 6).setValues(allFestivals);
  }

  PropertiesService.getScriptProperties().setProperty(
    "lastFestivalCollectionAt",
    new Date().toISOString(),
  );

  Logger.log("------------------------------");
  Logger.log("전체 수집 축제 수: " + allFestivals.length);
  Logger.log("===== 축제 수집 완료 =====");
}

// 기본 화면은 index.html로 제공하고, JSON 요청은 기존 데이터 형식으로 반환
function doGet(e) {
  const callback = e && e.parameter ? e.parameter.callback : "";
  const isJsonp = callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback);
  const isJsonRequest = e && e.parameter && e.parameter.format === "json";

  if (isJsonp || isJsonRequest) {
    const payload = getFestivalData();

    if (isJsonp) {
      return ContentService.createTextOutput(
        callback + "(" + JSON.stringify(payload) + ");",
      ).setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
      ContentService.MimeType.JSON,
    );
  }

  return HtmlService.createHtmlOutputFromFile("index").setTitle(
    "전국 축제 소식",
  );
}

// index.html에서 호출하는 축제 데이터 조회 함수
function getFestivalData() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("festa");

  if (!sheet) {
    return {
      success: false,
      message: "festa 시트를 찾을 수 없습니다.",
      festivals: [],
    };
  }

  const lastRow = sheet.getLastRow();
  const festivals = [];

  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();

    rows.forEach((row) => {
      if (!row[0]) return;

      festivals.push({
        name: row[0],
        period: row[1],
        location: row[2],
        contact: row[3],
        description: row[4],
        imageUrl: row[5],
      });
    });
  }

  return {
    success: true,
    festivals: festivals,
    updatedAt: PropertiesService.getScriptProperties().getProperty(
      "lastFestivalCollectionAt",
    ),
  };
}

// users 시트의 이메일 주소마다 festa 시트의 축제 뉴스를 개별 발송

/**
 * 이번 주 축제만 골라 축제 소식 이메일 발송
 * - 기간이 이번 주와 겹치는 축제만 표시
 * - 날짜 뒤에 요일 표시
 * - 축제 이미지와 설명 표시
 * - 축제 분위기의 코랄/오렌지/보라색 디자인
 * - 하단에 홈페이지 이동 버튼 표시
 */

function sendFestivalNewsEmails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const festaSheet = ss.getSheetByName("festa");
  const usersSheet = ss.getSheetByName("users");

  if (!festaSheet || !usersSheet) {
    throw new Error("festa 또는 users 시트를 찾을 수 없습니다.");
  }

  const timezone = "Asia/Seoul";

  // ==========================================
  // 1. 이번 주 월요일 ~ 일요일 계산
  // ==========================================

  const todayText = Utilities.formatDate(new Date(), timezone, "yyyy-MM-dd");

  const todayParts = todayText.split("-").map(Number);

  const today = new Date(
    Date.UTC(todayParts[0], todayParts[1] - 1, todayParts[2]),
  );

  const dayOfWeek = today.getUTCDay();
  const daysFromMonday = (dayOfWeek + 6) % 7;

  const weekStart = new Date(today);
  weekStart.setUTCDate(today.getUTCDate() - daysFromMonday);

  const weekEnd = new Date(weekStart);
  weekEnd.setUTCDate(weekStart.getUTCDate() + 7);

  // 요일이 포함된 날짜 형식으로 변경
  const weekStartText = festaEmailFormatDate_(weekStart);

  const weekEndInclusive = new Date(weekEnd);
  weekEndInclusive.setUTCDate(weekEnd.getUTCDate() - 1);

  const weekEndText = festaEmailFormatDate_(weekEndInclusive);

  // ==========================================
  // 2. 축제 데이터 가져오기
  // ==========================================

  const festaData = festaSheet.getDataRange().getDisplayValues();

  if (festaData.length < 2) {
    throw new Error("축제 데이터가 없습니다.");
  }

  const festaHeaders = festaData[0];

  const nameIndex = festaHeaders.indexOf("축제명");
  const periodIndex = festaHeaders.indexOf("기간");
  const placeIndex = festaHeaders.indexOf("장소");
  const contactIndex = festaHeaders.indexOf("문의");
  const descriptionIndex = festaHeaders.indexOf("설명");
  const imageIndex = festaHeaders.indexOf("이미지 URL");

  if (
    nameIndex === -1 ||
    periodIndex === -1 ||
    placeIndex === -1 ||
    descriptionIndex === -1
  ) {
    throw new Error("festa 시트의 열 제목을 확인해 주세요.");
  }

  // ==========================================
  // 3. 이번 주에 진행되는 축제만 추리기
  // ==========================================

  const weeklyFestivals = [];

  for (let i = 1; i < festaData.length; i++) {
    const row = festaData[i];

    const name = row[nameIndex];
    const period = row[periodIndex];
    const place = row[placeIndex];
    const contact = contactIndex !== -1 ? row[contactIndex] : "";
    const description = row[descriptionIndex];
    const imageUrl = imageIndex !== -1 ? row[imageIndex] : "";

    if (!name || !period) continue;

    const dates = festaEmailParsePeriod_(period);

    if (!dates) {
      Logger.log("날짜 형식 확인 필요: " + name + " / " + period);
      continue;
    }

    // 축제 기간이 이번 주와 하루라도 겹치면 포함
    const overlapsThisWeek = dates.start < weekEnd && dates.end >= weekStart;

    if (overlapsThisWeek) {
      weeklyFestivals.push({
        name: name,
        period:
          festaEmailFormatDate_(dates.start) +
          " ~ " +
          festaEmailFormatDate_(dates.end),
        place: place,
        contact: contact,
        description: description,
        imageUrl: imageUrl,
      });
    }
  }

  Logger.log("이번 주 축제 개수: " + weeklyFestivals.length);

  // ==========================================
  // 4. 구독자 이메일 가져오기
  // ==========================================

  const usersData = usersSheet.getDataRange().getDisplayValues();

  if (usersData.length < 2) {
    throw new Error("등록된 구독자가 없습니다.");
  }

  const userHeaders = usersData[0];
  const emailIndex = userHeaders.indexOf("이메일");

  if (emailIndex === -1) {
    throw new Error("users 시트에서 이메일 열을 찾을 수 없습니다.");
  }

  const emails = [
    ...new Set(
      usersData
        .slice(1)
        .map((row) => row[emailIndex].trim())
        .filter((email) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)),
    ),
  ];

  if (emails.length === 0) {
    throw new Error("발송할 수 있는 이메일 주소가 없습니다.");
  }

  // ==========================================
  // 5. 홈페이지 주소 가져오기
  // ==========================================

  const websiteUrl = ScriptApp.getService().getUrl();

  if (!websiteUrl) {
    throw new Error(
      "웹 앱 주소를 가져올 수 없습니다. 웹 앱 배포 상태를 확인해 주세요.",
    );
  }

  // ==========================================
  // 6. 이메일 내용 만들기
  // ==========================================

  const subject =
    "🎉 FESTA WEEK | 이번 주 축제 소식 (" +
    weekStartText +
    " ~ " +
    weekEndText +
    ")";

  let htmlBody = `
    <div style="
      margin:0;
      padding:35px 15px;
      background:#FFF5ED;
      font-family:Arial,'Malgun Gothic',sans-serif;
      color:#403044;
    ">

      <div style="
        max-width:650px;
        margin:0 auto;
        background:#FFFCF8;
        border-radius:18px;
        overflow:hidden;
      ">

        <!-- 헤더 -->
        <div style="
          background:linear-gradient(135deg,#F28A50,#ED7180,#9272B8);
          padding:38px 25px;
          text-align:center;
          color:#ffffff;
        ">
          <div style="
            font-size:13px;
            letter-spacing:3px;
            color:#FFF0E8;
            margin-bottom:12px;
          ">
            LOCAL FESTIVAL NEWS
          </div>

          <div style="
            font-size:30px;
            font-weight:bold;
            letter-spacing:1px;
          ">
            FESTA WEEK
          </div>

          <div style="
            margin-top:15px;
            font-size:15px;
            color:#ffffff;
          ">
            이번 주에 즐길 수 있는 축제를 만나보세요!
          </div>
        </div>

        <!-- 기간 안내 -->
        <div style="
          padding:25px 25px 10px;
          text-align:center;
        ">
          <div style="
            font-size:14px;
            color:#9B8795;
          ">
            THIS WEEK
          </div>

          <div style="
            margin-top:8px;
            font-size:19px;
            font-weight:bold;
            color:#D96F50;
          ">
            ${weekStartText} ~ ${weekEndText}
          </div>

          <div style="
            margin-top:10px;
            font-size:14px;
            color:#897B87;
          ">
            이번 주에 진행되는 축제 ${weeklyFestivals.length}개
          </div>
        </div>
  `;

  // ==========================================
  // 7. 축제 카드 만들기
  // ==========================================

  if (weeklyFestivals.length > 0) {
    weeklyFestivals.forEach((festival, index) => {
      const safeName = festaEmailEscapeHtml_(festival.name);
      const safePeriod = festaEmailEscapeHtml_(festival.period);
      const safePlace = festaEmailEscapeHtml_(festival.place);
      const safeContact = festaEmailEscapeHtml_(festival.contact);
      const safeDescription = festaEmailEscapeHtml_(
        festival.description || "축제 상세 정보를 확인해 보세요.",
      );

      const safeImageUrl = /^https?:\/\//i.test(festival.imageUrl)
        ? festaEmailEscapeHtml_(festival.imageUrl)
        : "";

      htmlBody += `
        <div style="
          margin:20px 25px;
          border:1px solid #F0DFD8;
          border-radius:14px;
          overflow:hidden;
          background:#FFFFFF;
        ">

          ${
            safeImageUrl
              ? `
                <img
                  src="${safeImageUrl}"
                  alt="${safeName}"
                  style="
                    display:block;
                    width:100%;
                    max-height:300px;
                    object-fit:cover;
                  "
                >
              `
              : `
                <div style="
                  padding:35px 15px;
                  background:#FFF0E7;
                  text-align:center;
                  color:#D98564;
                  font-size:14px;
                ">
                  FESTIVAL IMAGE
                </div>
              `
          }

          <div style="padding:22px;">

            <div style="
              font-size:12px;
              color:#E27A59;
              font-weight:bold;
              margin-bottom:9px;
            ">
              FESTIVAL ${String(index + 1).padStart(2, "0")}
            </div>

            <div style="
              font-size:21px;
              font-weight:bold;
              color:#403044;
              line-height:1.5;
              margin-bottom:12px;
            ">
              ${safeName}
            </div>

            <div style="
              font-size:14px;
              line-height:1.8;
              color:#685B69;
            ">
              <div><strong>📅 기간</strong> : ${safePeriod}</div>
              <div><strong>📍 장소</strong> : ${safePlace}</div>

              ${
                safeContact
                  ? `<div><strong>☎ 문의</strong> : ${safeContact}</div>`
                  : ""
              }
            </div>

            <div style="
              margin-top:16px;
              padding-top:15px;
              border-top:1px solid #F0E6E1;
              font-size:14px;
              line-height:1.8;
              color:#786D79;
              white-space:pre-line;
            ">
              ${safeDescription}
            </div>

          </div>
        </div>
      `;
    });
  } else {
    htmlBody += `
      <div style="
        margin:25px;
        padding:35px 20px;
        text-align:center;
        background:#FFF4EC;
        border-radius:14px;
      ">
        <div style="font-size:35px;">🌿</div>

        <div style="
          margin-top:15px;
          font-size:18px;
          font-weight:bold;
          color:#403044;
        ">
          이번 주에는 예정된 축제가 없습니다.
        </div>

        <div style="
          margin-top:10px;
          font-size:14px;
          color:#897B87;
          line-height:1.7;
        ">
          새로운 축제 소식은 홈페이지에서 확인해 보세요!
        </div>
      </div>
    `;
  }

  // ==========================================
  // 8. 홈페이지 이동 버튼
  // ==========================================

  htmlBody += `
        <div style="
          margin:35px 25px;
          padding:30px 20px;
          background:#FFF0E7;
          border-radius:14px;
          text-align:center;
        ">

          <div style="
            font-size:19px;
            font-weight:bold;
            color:#403044;
          ">
            더 많은 축제가 궁금하다면?
          </div>

          <div style="
            margin-top:10px;
            font-size:14px;
            color:#897B87;
            line-height:1.7;
          ">
            전국의 다양한 축제 정보를 홈페이지에서 만나보세요.
          </div>

          <a
            href="${festaEmailEscapeHtml_(websiteUrl)}"
            target="_blank"
            style="
              display:inline-block;
              margin-top:20px;
              padding:14px 30px;
              background:linear-gradient(135deg,#F28A50,#ED7180);
              color:#ffffff;
              text-decoration:none;
              font-size:15px;
              font-weight:bold;
              border-radius:30px;
            "
          >
            FESTA WEEK 바로가기 →
          </a>

        </div>

        <!-- 푸터 -->
        <div style="
          padding:25px 15px;
          background:#49364F;
          text-align:center;
          color:#F4E8F0;
          font-size:12px;
          line-height:1.8;
        ">
          FESTA WEEK<br>
          전국 지역축제 정보 서비스
        </div>

      </div>
    </div>
  `;

  // ==========================================
  // 9. 일반 텍스트 메일도 함께 구성
  // ==========================================

  let plainBody =
    "FESTA WEEK - 이번 주 축제 소식\n" +
    weekStartText +
    " ~ " +
    weekEndText +
    "\n\n";

  if (weeklyFestivals.length > 0) {
    weeklyFestivals.forEach((festival, index) => {
      plainBody +=
        index +
        1 +
        ". " +
        festival.name +
        "\n" +
        "기간: " +
        festival.period +
        "\n" +
        "장소: " +
        festival.place +
        "\n" +
        "설명: " +
        festival.description +
        "\n\n";
    });
  } else {
    plainBody += "이번 주에는 예정된 축제가 없습니다.\n\n";
  }

  plainBody += "더 많은 축제가 궁금하다면?\n" + websiteUrl;

  // ==========================================
  // 10. 이메일 발송
  // ==========================================

  const remainingQuota = MailApp.getRemainingDailyQuota();

  if (remainingQuota < emails.length) {
    throw new Error(
      "이메일 발송 가능 수량이 부족합니다. 남은 수량: " + remainingQuota,
    );
  }

  emails.forEach((email) => {
    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: plainBody,
      htmlBody: htmlBody,
      name: "FESTA WEEK",
    });

    Logger.log("메일 발송 완료: " + email);
  });

  Logger.log("이번 주 축제 개수: " + weeklyFestivals.length);
  Logger.log("메일 발송 대상: " + emails.length + "명");
}

// ==========================================
// 날짜 형식 변환 함수
// 예: 2026.12.01.(화)
// ==========================================

function festaEmailFormatDate_(date) {
  const weekdays = ["일", "월", "화", "수", "목", "금", "토"];

  const year = date.getUTCFullYear();
  const month = String(date.getUTCMonth() + 1).padStart(2, "0");
  const day = String(date.getUTCDate()).padStart(2, "0");
  const weekday = weekdays[date.getUTCDay()];

  return `${year}.${month}.${day}.(${weekday})`;
}

// ==========================================
// 날짜 형식 변환 함수
// 예: 2026.12.01.(화) ~ 2026.12.07.(월)
// ==========================================

function festaEmailParsePeriod_(periodText) {
  if (!periodText) return null;

  const text = String(periodText).trim();

  // 날짜만 추출 (시간의 16:00, 21:00은 무시)
  const datePattern =
    /(\d{4})\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})|(\d{1,2})\s*[./-]\s*(\d{1,2})/g;

  const matches = [...text.matchAll(datePattern)];

  if (matches.length === 0) return null;

  const currentYear = new Date().getFullYear();

  function makeDate(match, year) {
    const dateYear = match[1] ? Number(match[1]) : year;
    const month = Number(match[1] ? match[2] : match[4]);
    const day = Number(match[1] ? match[3] : match[5]);

    const date = new Date(Date.UTC(dateYear, month - 1, day));

    if (
      date.getUTCFullYear() !== dateYear ||
      date.getUTCMonth() !== month - 1 ||
      date.getUTCDate() !== day
    ) {
      return null;
    }

    return {
      date: date,
      year: dateYear,
      hasYear: Boolean(match[1]),
    };
  }

  const startInfo = makeDate(matches[0], currentYear);

  if (!startInfo) return null;

  // 날짜가 하나뿐인 축제
  if (matches.length === 1) {
    return {
      start: startInfo.date,
      end: startInfo.date,
    };
  }

  // 종료 날짜가 생략된 경우 시작 연도 사용
  const endInfo = makeDate(matches[1], startInfo.year);

  if (!endInfo) return null;

  let endDate = endInfo.date;

  // 연도가 생략된 종료일이 시작일보다 앞서면 다음 해로 처리
  if (!endInfo.hasYear && endDate < startInfo.date) {
    endDate = new Date(
      Date.UTC(
        startInfo.year + 1,
        endInfo.date.getUTCMonth(),
        endInfo.date.getUTCDate(),
      ),
    );
  }

  if (endDate < startInfo.date) return null;

  return {
    start: startInfo.date,
    end: endDate,
  };
}

// ==========================================
// HTML 특수문자 처리 함수
// ==========================================

function festaEmailEscapeHtml_(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

// 이메일 구독 신청 정보를 users 시트에 저장
function subscribeUser(name, email) {
  name = String(name || "").trim();
  email = String(email || "")
    .trim()
    .toLowerCase();

  // 입력값 확인
  if (!name || !email) {
    return {
      success: false,
      message: "이름과 이메일을 모두 입력해 주세요.",
    };
  }

  const emailPattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  if (!emailPattern.test(email)) {
    return {
      success: false,
      message: "올바른 이메일 주소를 입력해 주세요.",
    };
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("users");

  if (!sheet) {
    return {
      success: false,
      message: "users 시트를 찾을 수 없습니다.",
    };
  }

  // 시트가 비어 있다면 제목 행 생성
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["이름", "이메일", "구독여부"]);
  }

  const lastRow = sheet.getLastRow();

  // 기존 이메일이 있는지 확인
  if (lastRow >= 2) {
    const users = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

    for (let i = 0; i < users.length; i++) {
      const savedEmail = String(users[i][1] || "")
        .trim()
        .toLowerCase();

      if (savedEmail === email) {
        // 이미 등록된 이메일이면 구독 상태 갱신
        sheet.getRange(i + 2, 1, 1, 3).setValues([[name, email, "구독중"]]);

        return {
          success: true,
          message: "이미 등록된 이메일입니다. 구독 상태를 갱신했습니다.",
        };
      }
    }
  }

  // 신규 구독자 추가
  sheet.appendRow([name, email, "구독중"]);

  return {
    success: true,
    message: "구독 신청이 완료되었습니다!",
  };
}

function checkLastCollectionTime() {
  const savedTime = PropertiesService.getScriptProperties().getProperty(
    "lastFestivalCollectionAt",
  );

  Logger.log("저장된 수집 시간: " + savedTime);
}
