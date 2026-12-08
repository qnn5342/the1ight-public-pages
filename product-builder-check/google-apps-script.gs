/**
 * the1ight — Product Builder Check (25 câu) · Google Apps Script Web App
 *
 * HƯỚNG DẪN TRIỂN KHAI:
 * 1. Mở Google Sheet muốn lưu dữ liệu → Extensions → Apps Script.
 * 2. Xóa code mẫu mặc định, dán toàn bộ file này vào và nhấn Save.
 * 3. Nhấn Deploy → New deployment → Type: Web app:
 *    - Description: Product Builder Check v2
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Cấp quyền Google Sheet + Gửi email (MailApp) khi Google hỏi.
 * 5. Copy URL Web App (dạng https://script.google.com/macros/s/.../exec)
 *    và dán vào CONFIG.leadEndpoint trong product-builder-check/index.html.
 */

const SHEET_NAME = 'Leads';
const SPREADSHEET_ID = ''; // Để trống để dùng chính Google Sheet đang gắn script; chỉ điền nếu chạy script độc lập
const COURSE_EMAIL_URL = 'https://the1ight.com/vibe-coding-for-newbie/?utm_source=product-builder-check&utm_medium=email&utm_campaign=vibe-coding-dec2026';
const ZALO_URL = 'https://zalo.me/0388148327';

const HEADERS = [
  'Timestamp (GMT+7)',
  'Name',
  'Email',
  'Phone',
  'Role',
  'Goal',
  'Total Score',
  '101 Score',
  '201 Score',
  'Badge',
  'Recommendation',
  'Top Gaps',
  'Group Scores',
  'Consent Contact',
  'Consent Marketing',
  'UTM'
];

function doGet() {
  return jsonResponse({ ok: true, service: 'the1ight-product-builder-check' });
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '';
    if (!raw) {
      return jsonResponse({ ok: false, error: 'Empty payload' });
    }

    const data = JSON.parse(raw);
    const name = String(data.name || '').trim();
    const email = String(data.email || '').trim();
    const phone = String(data.phone || '').trim();
    const role = String(data.role || '').trim();
    const goal = String(data.goal || '').trim();
    const totalScore = String(data.totalScore || '').trim();
    const score101 = String(data.score101 || '').trim();
    const score201 = String(data.score201 || '').trim();
    const badge = String(data.badge || '').trim();
    const recommendation = String(data.recommendation || '').trim();
    const topGaps = Array.isArray(data.topGaps) ? data.topGaps : [];
    const groupScores = Array.isArray(data.groupScores) ? data.groupScores : [];
    const consent = data.consent && typeof data.consent === 'object' ? data.consent : {};
    const attribution = data.attribution && typeof data.attribution === 'object' ? data.attribution : {};

    const timestampVN = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');

    const topGapsText = topGaps.length
      ? topGaps.map(function (g) {
          return (g.name || '') + (g.score ? ' (' + g.score + ')' : '');
        }).join(' | ')
      : 'Không có lỗ hổng lớn';

    const groupScoresText = groupScores.length
      ? groupScores.map(function (g) {
          if (typeof g === 'object' && g !== null) {
            return (g.name || '') + ': ' + (g.score || '');
          }
          return String(g);
        }).join(' | ')
      : '';

    const utmText = Object.keys(attribution)
      .filter(function (k) { return attribution[k]; })
      .map(function (k) { return k + '=' + attribution[k]; })
      .join('&');

    // Ghi dữ liệu vào tab Leads (tự tạo tab & dòng tiêu đề nếu chưa có)
    const lock = LockService.getScriptLock();
    lock.tryLock(10000);
    try {
      const ss = SPREADSHEET_ID
        ? SpreadsheetApp.openById(SPREADSHEET_ID)
        : SpreadsheetApp.getActiveSpreadsheet();
      let sheet = ss.getSheetByName(SHEET_NAME);
      if (!sheet) {
        sheet = ss.insertSheet(SHEET_NAME);
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(HEADERS);
        sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
        sheet.setFrozenRows(1);
      }

      sheet.appendRow([
        timestampVN,
        safeCell(name),
        safeCell(email),
        safeCell(phone),
        safeCell(role),
        safeCell(goal),
        safeCell(totalScore),
        safeCell(score101),
        safeCell(score201),
        safeCell(badge),
        safeCell(recommendation),
        safeCell(topGapsText),
        safeCell(groupScoresText),
        consent.contact ? 'Yes' : 'No',
        consent.marketing ? 'Yes' : 'No',
        safeCell(utmText)
      ]);
    } finally {
      try { lock.releaseLock(); } catch (_) {}
    }

    // Gửi email tóm tắt lộ trình cải thiện (bọc try/catch để không làm hỏng việc ghi Sheet)
    if (isValidEmail(email)) {
      try {
        sendImprovementEmail({
          name: name,
          email: email,
          totalScore: totalScore,
          score101: score101,
          score201: score201,
          badge: badge,
          recommendation: recommendation,
          topGaps: topGaps
        });
      } catch (mailErr) {
        console.error('MailApp.sendEmail failed:', mailErr);
      }
    }

    return jsonResponse({ ok: true });
  } catch (err) {
    console.error('doPost error:', err);
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function sendImprovementEmail(info) {
  const displayName = info.name || 'bạn';
  const subject = '[the1ight] Tóm tắt kết quả Product Builder Check (' + (info.totalScore || '25 câu') + ') & gợi ý cải thiện';

  const plainGaps = info.topGaps.length
    ? info.topGaps.map(function (g, idx) {
        var line = (idx + 1) + '. ' + (g.name || '') + (g.score ? ' (' + g.score + ')' : '');
        if (g.summary) line += ' — ' + g.summary;
        if (g.tip) line += '\n   Gợi ý làm ngay: ' + g.tip;
        return line;
      }).join('\n')
    : 'Bạn không có lỗ hổng lớn trong 25 tình huống. Bước tốt nhất lúc này là kiểm chứng trực tiếp trên dự án thật của bạn.';

  const plainBody = [
    'Chào ' + displayName + ',',
    '',
    'Cảm ơn bạn đã dành thời gian hoàn thành bài đánh giá Product Builder Check (25 câu thực chiến) của the1ight.',
    '',
    'TÓM TẮT KẾT QUẢ CỦA BẠN:',
    '- Tổng điểm: ' + (info.totalScore || '-'),
    '- Danh hiệu: ' + (info.badge || '-'),
    '- Phần 1 · Xây đúng thứ (101): ' + (info.score101 || '-'),
    '- Phần 2 · Dựng đúng cách (201): ' + (info.score201 || '-'),
    '- Gợi ý điểm bắt đầu: ' + (info.recommendation || '-'),
    '',
    'NHỮNG LỖ HỔNG NÊN CẢI THIỆN TRƯỚC:',
    plainGaps,
    '',
    'Nếu bạn muốn xây chắc lại toàn bộ nền tảng từ tư duy sản phẩm (101) đến làm việc kỷ luật với Coding Agent, backend & vận hành (201), bạn có thể xem chi tiết lộ trình Vibe Coding 101+201 tại đây:',
    COURSE_EMAIL_URL,
    '',
    'Hoặc nếu muốn trao đổi nhanh về dự án bạn đang build, bạn có thể nhắn trực tiếp qua Zalo the1ight: ' + ZALO_URL,
    '',
    'Chúc bạn sớm đưa sản phẩm của mình tới tay người dùng thật,',
    'Đội ngũ the1ight'
  ].join('\n');

  const htmlGaps = info.topGaps.length
    ? info.topGaps.map(function (g) {
        return (
          '<li style="margin:0 0 12px;line-height:1.6;">' +
            '<strong style="color:#FFD94C;">' + escapeHtml(g.name || '') +
            (g.score ? ' (' + escapeHtml(g.score) + ')' : '') + '</strong>' +
            (g.summary ? '<br><span style="color:#d6e3e3;">' + escapeHtml(g.summary) + '</span>' : '') +
            (g.tip ? '<br><span style="color:#f3f2ec;"><em>Gợi ý làm ngay:</em> ' + escapeHtml(g.tip) + '</span>' : '') +
          '</li>'
        );
      }).join('')
    : '<li style="margin:0;line-height:1.6;color:#d6e3e3;">Bạn đã xử lý rất tốt cả 25 tình huống. Bước giá trị nhất tiếp theo là kiểm chứng trực tiếp trên dự án thật của bạn.</li>';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;background:#16343A;color:#f3f2ec;border-radius:14px;overflow:hidden;border:1px solid #36545a;">' +
      '<div style="background:#152B2F;padding:28px 32px;border-bottom:2px solid #FFD94C;">' +
        '<p style="margin:0 0 6px;font-size:11px;font-weight:700;letter-spacing:.16em;text-transform:uppercase;color:#FFD94C;">THE1IGHT · PRODUCT BUILDER CHECK</p>' +
        '<h1 style="margin:0;font-size:24px;line-height:1.25;color:#f3f2ec;">Tóm tắt kết quả &amp; gợi ý cải thiện</h1>' +
      '</div>' +
      '<div style="padding:28px 32px;">' +
        '<p style="margin:0 0 14px;font-size:15px;line-height:1.65;">Chào <strong>' + escapeHtml(displayName) + '</strong>,</p>' +
        '<p style="margin:0 0 20px;font-size:15px;line-height:1.65;color:#d6e3e3;">Cảm ơn bạn đã hoàn thành bài kiểm tra 25 câu thực chiến dành cho Vibe Coder. Dưới đây là bản tóm tắt để bạn tiện xem lại điểm mạnh và những lỗ hổng nên ưu tiên vá trước:</p>' +
        '<div style="background:#152B2F;border:1px solid #36545a;border-radius:10px;padding:18px 20px;margin-bottom:22px;">' +
          '<p style="margin:0 0 6px;font-size:12px;letter-spacing:.12em;text-transform:uppercase;color:#FFD94C;font-weight:700;">DANH HIỆU NĂNG LỰC</p>' +
          '<p style="margin:0 0 12px;font-size:22px;font-weight:700;color:#f3f2ec;">' + escapeHtml(info.badge || '-') + ' <span style="color:#FFD94C;">(' + escapeHtml(info.totalScore || '-') + ')</span></p>' +
          '<p style="margin:0 0 4px;font-size:14px;color:#b6c8c8;">• Phần 1 · Xây đúng thứ (101): <strong style="color:#f3f2ec;">' + escapeHtml(info.score101 || '-') + '</strong></p>' +
          '<p style="margin:0 0 4px;font-size:14px;color:#b6c8c8;">• Phần 2 · Dựng đúng cách (201): <strong style="color:#f3f2ec;">' + escapeHtml(info.score201 || '-') + '</strong></p>' +
          '<p style="margin:8px 0 0;font-size:14px;color:#b6c8c8;">• Gợi ý điểm bắt đầu: <strong style="color:#FFD94C;">' + escapeHtml(info.recommendation || '-') + '</strong></p>' +
        '</div>' +
        '<h2 style="margin:0 0 12px;font-size:17px;color:#f3f2ec;">Những lỗ hổng lớn nhất nên cải thiện trước</h2>' +
        '<ul style="margin:0 0 24px;padding-left:20px;font-size:14px;">' + htmlGaps + '</ul>' +
        '<p style="margin:0 0 18px;font-size:14px;line-height:1.65;color:#d6e3e3;">Nếu bạn muốn đi bài bản từ tư duy sản phẩm, viết PRD, làm MVP (101) đến làm chủ Coding Agent, Git, phân quyền và deploy vận hành (201), bạn có thể tham khảo giáo trình chi tiết bên dưới:</p>' +
        '<div style="text-align:center;margin:24px 0;">' +
          '<a href="' + COURSE_EMAIL_URL + '" style="display:inline-block;background:#FFD94C;color:#142d32;padding:13px 26px;border-radius:8px;font-weight:700;font-size:15px;text-decoration:none;">Xem lộ trình Vibe Coding 101 + 201 →</a>' +
        '</div>' +
        '<p style="margin:18px 0 0;font-size:13px;line-height:1.6;color:#b6c8c8;">Cần trao đổi nhanh về dự án thực tế bạn đang làm? Nhắn trực tiếp qua <a href="' + ZALO_URL + '" style="color:#FFD94C;">Zalo the1ight</a> hoặc trả lời ngay email này nhé.</p>' +
      '</div>' +
      '<div style="padding:16px 32px;background:#152B2F;border-top:1px solid #36545a;text-align:center;font-size:12px;color:#b6c8c8;">' +
        '© the1ight · Tự chủ sự nghiệp nhờ AI.' +
      '</div>' +
    '</div>';

  MailApp.sendEmail({
    to: info.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: 'the1ight'
  });
}

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function safeCell(value) {
  const s = String(value == null ? '' : value);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function escapeHtml(str) {
  return String(str == null ? '' : str).replace(/[&<>"']/g, function (c) {
    return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
  });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
