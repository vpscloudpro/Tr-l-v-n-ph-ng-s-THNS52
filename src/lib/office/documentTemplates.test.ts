import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DOCUMENT_TEMPLATES,
  parseListFromText,
  renderTemplateText,
} from './documentTemplates';

test('parseListFromText detects CSV/semicolon delimiters and creates headers + rows', () => {
  const csv = 'Họ tên,Phòng ban,Số điện thoại\nNguyễn An,Kế toán,0901234567\nTrần Bình,Kinh doanh,0912345678';
  const parsed = parseListFromText(csv);
  assert.deepEqual(parsed.headers, ['Họ tên', 'Phòng ban', 'Số điện thoại']);
  assert.equal(parsed.rows.length, 2);
  assert.deepEqual(parsed.rows[0], ['Nguyễn An', 'Kế toán', '0901234567']);
});

test('parseListFromText handles numbered plain text lists with colons', () => {
  const raw = '1. Chuẩn bị báo cáo: Hoàn thành trước thứ 6\n2. Đặt văn phòng phẩm\n- Gửi thông báo họp';
  const parsed = parseListFromText(raw);
  assert.deepEqual(parsed.headers, ['STT', 'Hạng mục / Nội dung', 'Chi tiết / Ghi chú']);
  assert.equal(parsed.rows.length, 3);
  assert.deepEqual(parsed.rows[0], ['1', 'Chuẩn bị báo cáo', 'Hoàn thành trước thứ 6']);
  assert.deepEqual(parsed.rows[1], ['2', 'Đặt văn phòng phẩm', '']);
  assert.deepEqual(parsed.rows[2], ['3', 'Gửi thông báo họp', '']);
});

test('renderTemplateText substitutes Vietnamese template placeholders cleanly', () => {
  const leave = DOCUMENT_TEMPLATES.find((t) => t.id === 'leave-request');
  assert.ok(leave);
  const output = renderTemplateText(leave.bodyTemplate, {
    recipient: 'Ban Giám đốc',
    employeeName: 'Lê Minh Tuấn',
    position: 'Kỹ sư hệ thống',
    fromDate: '25/11/2026',
    toDate: '27/11/2026',
    totalDays: '03 ngày',
    reason: 'Nghỉ phép năm',
    handoverTo: 'Phạm Lan',
  });

  assert.match(output, /Lê Minh Tuấn/);
  assert.match(output, /03 ngày/);
  assert.doesNotMatch(output, /\{\{/);

  const decision = DOCUMENT_TEMPLATES.find((t) => t.id === 'decision');
  assert.ok(decision);
  assert.equal(decision.defaultTitle, 'QUYẾT ĐỊNH');
  assert.match(decision.defaultDocNumber, /\/QĐ-/);
  assert.ok(decision.defaultAbstract.length > 0);
  assert.ok(decision.defaultRecipients.length > 0);
});
