import test from 'node:test';
import assert from 'node:assert/strict';
import {
  calculateInvoiceTotals,
  formatVnd,
  numberToVietnameseWords,
} from './vietnameseMoney';

test('numberToVietnameseWords handles zero and small numbers', () => {
  assert.equal(numberToVietnameseWords(0), 'Không đồng');
  assert.equal(numberToVietnameseWords(5), 'Năm đồng chẵn');
  assert.equal(numberToVietnameseWords(15), 'Mười lăm đồng chẵn');
  assert.equal(numberToVietnameseWords(21), 'Hai mươi mốt đồng chẵn');
  assert.equal(numberToVietnameseWords(105), 'Một trăm linh năm đồng chẵn');
});

test('numberToVietnameseWords handles thousands, millions, and billions accurately', () => {
  assert.equal(
    numberToVietnameseWords(1_250_000),
    'Một triệu hai trăm năm mươi nghìn đồng chẵn'
  );
  assert.equal(
    numberToVietnameseWords(2_500_000),
    'Hai triệu năm trăm nghìn đồng chẵn'
  );
  assert.equal(
    numberToVietnameseWords(1_005_000),
    'Một triệu không trăm linh năm nghìn đồng chẵn'
  );
  assert.equal(
    numberToVietnameseWords(1_000_000_000),
    'Một tỷ đồng chẵn'
  );
});

test('calculateInvoiceTotals computes subtotal, discount, VAT, and amount in words', () => {
  const totals = calculateInvoiceTotals(
    [
      { id: '1', description: 'Giấy in A4', unit: 'Ram', quantity: 10, unitPrice: 90000 },
      { id: '2', description: 'Mực in', unit: 'Hộp', quantity: 2, unitPrice: 550000 },
    ],
    10,
    100000
  );

  assert.equal(totals.subtotal, 2000000);
  assert.equal(totals.discount, 100000);
  assert.equal(totals.taxableBase, 1900000);
  assert.equal(totals.vatAmount, 190000);
  assert.equal(totals.grandTotal, 2090000);
  assert.equal(
    totals.amountInWords,
    'Hai triệu không trăm chín mươi nghìn đồng chẵn'
  );
});

test('formatVnd formats tabular Vietnamese currency string', () => {
  assert.match(formatVnd(1250000), /1[.,]250[.,]000\s₫/);
});
