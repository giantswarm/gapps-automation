import assert from 'node:assert/strict';
import fs from 'fs';
import zlib from 'zlib';

const {PdfText, SheetUtil} = (await import('../lib-output/lib.js')).default;

/** Call some function in the code under test which doesn't export anything, without polluting our scope. */
function createTestFunctionWrapper(fileName, functionName) {
    return Function(`"use strict"; ${fs.readFileSync(fileName)}; return ${functionName}(...arguments);`);
}

globalThis.SheetUtil = SheetUtil;

const COST = 'ai-cost/Cost.js';
const parseInvoice_ = createTestFunctionWrapper(COST, 'parseInvoice_');
const INVOICE_SOURCES = Function(`"use strict"; ${fs.readFileSync(COST)}; return INVOICE_SOURCES;`)();
const parseClaudeInvoice_ = lines => parseInvoice_(lines, INVOICE_SOURCES['claude-code']);
const parseChatgptInvoice_ = lines => parseInvoice_(lines, INVOICE_SOURCES['chatgpt']);
const staticRowsFromInvoices_ = createTestFunctionWrapper(COST, 'staticRowsFromInvoices_');
const parseInvoiceDate_ = createTestFunctionWrapper(COST, 'parseInvoiceDate_');
const parseMoney_ = createTestFunctionWrapper(COST, 'parseMoney_');


// inflate: zlib and raw streams, stored, fixed and dynamic Huffman blocks
const sample = Buffer.from(Array.from({length: 5000}, (_, i) => 'line ' + (i % 37) + ' of text ' + (i * 7919 % 1000) + '\n').join(''));
for (const [name, compressed] of [
    ['zlib default', zlib.deflateSync(sample)],
    ['zlib stored', zlib.deflateSync(sample, {level: 0})],
    ['raw best', zlib.deflateRawSync(sample, {level: 9})],
    ['zlib fixed', zlib.deflateSync(Buffer.from('short'))],
    ['zlib empty', zlib.deflateSync(Buffer.alloc(0))],
]) {
    assert.deepEqual(Buffer.from(PdfText.inflate(new Uint8Array(compressed))), name === 'zlib fixed'
        ? Buffer.from('short') : name === 'zlib empty' ? Buffer.alloc(0) : sample, `inflate ${name} failed`);
}
assert.throws(() => PdfText.inflate(new Uint8Array(zlib.deflateSync(sample)).subarray(0, 100)), /Unexpected end/);


/** Build a single page PDF like the Stripe invoices: one Type0/Identity-H font, glyphs positioned one by one.
 *
 * '-' is mapped to U+0000 in /ToUnicode (like the hyphen in the real invoices).
 *
 * @param {Array<[number, number, string]>} texts The texts to show as [x, y from top, text].
 */
function buildPdf(texts) {
    const chars = [...new Set(texts.map(t => t[2]).join(''))];
    const cid = ch => 0x100 + chars.indexOf(ch);
    const hex = n => n.toString(16).toUpperCase().padStart(4, '0');

    // y axis flipped like in the real invoices
    let content = '.24 0 0 -.24 0 792 cm\nq\n4.1666665 0 0 4.1666665 0 0 cm\n';
    for (const [x, y, text] of texts) {
        content += `BT\n/F4 7.5 Tf\n1 0 0 -1 ${x} ${y} Tm\n`;
        content += [...text].map(ch => `<${hex(cid(ch))}> Tj`).join(' 4.5 0 Td ') + '\nET\n';
    }
    content += 'Q\n';

    const cmap = '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n1 begincodespacerange\n<0000> <FFFF>\n'
        + `endcodespacerange\n${chars.length} beginbfchar\n`
        + chars.map(ch => `<${hex(cid(ch))}> <${ch === '-' ? '0000' : hex(ch.charCodeAt(0))}>`).join('\n')
        + '\nendbfchar\nendcmap\nend\nend\n';

    const objects = [
        '<< /Type /Catalog /Pages 2 0 R >>',
        '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F4 4 0 R >> >> /Contents 5 0 R >>',
        '<< /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /Identity-H /DescendantFonts [6 0 R] /ToUnicode 7 0 R >>',
        {dict: '<< /Length 0 R /Filter /FlateDecode >>', data: zlib.deflateSync(Buffer.from(content, 'latin1'))},
        `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Test /CIDToGIDMap /Identity /DW 0 /W [256 ${255 + chars.length} 600] >>`,
        {dict: '<< /Length 8 0 R >>', data: Buffer.from(cmap, 'latin1')},
        null,  // length of object 7, set below
    ];
    objects[7] = String(objects[6].data.length);
    objects[4].dict = `<< /Length ${objects[4].data.length} /Filter /FlateDecode >>`;

    const parts = [Buffer.from('%PDF-1.4\n%\xf6\xe4\xfc\xdf\n', 'latin1')];
    objects.forEach((obj, i) => {
        if (typeof obj === 'string') {
            parts.push(Buffer.from(`${i + 1} 0 obj\n${obj}\nendobj\n`, 'latin1'));
        } else {
            parts.push(Buffer.from(`${i + 1} 0 obj\n${obj.dict}\nstream\n`, 'latin1'), obj.data, Buffer.from('\nendstream\nendobj\n'));
        }
    });
    parts.push(Buffer.from(`trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\n%%EOF\n`));
    return Buffer.concat(parts);
}

// an invoice laid out like the real ones (glyph advance 4.5 per char at 7.5pt, cells far apart)
const invoicePdf = buildPdf([
    [30, 60, 'Invoice'],
    [30, 80, 'Invoice number'], [130, 80, 'ABCD1234-0007'],
    [30, 90, 'Date of issue'], [130, 90, 'October 2, 2026'],
    [30, 120, 'Anthropic, PBC'], [300, 120, 'Bill to'],
    [30, 200, 'Description'], [350, 200, 'Qty'], [420, 200, 'Unit price'], [500, 200, 'Tax'], [550, 200, 'Amount'],
    [500, 208, '[1]'],
    [30, 215, 'Team plan Standard seat'], [350, 215, '34'], [420, 215, '€21.04'], [500, 215, '0%'], [550, 215, '€715.36'],
    [30, 223, 'Oct 2 2026 to Nov 2 2026'],
    [30, 235, 'Remaining time on 1 Premium seat'], [350, 235, '1'], [420, 235, '€50.00'], [500, 235, '0%'], [550, 235, '€50.00'],
    [30, 255, 'Auto recharge extra usage, Team plan'], [350, 255, '1'], [420, 255, '€450.8172472'], [500, 255, '0%'], [550, 255, '€450.82'],
    [300, 280, 'Subtotal'], [550, 280, '€1,216.18'],
    [300, 290, 'Total'], [550, 290, '€1,216.18'],
    [300, 300, 'Amount due'], [550, 300, '€1,216.18'],
]);

const lines = PdfText.extractLines(invoicePdf);
assert.deepEqual(lines[0], {page: 1, cells: ['Invoice'], text: 'Invoice'});
assert.deepEqual(lines[1].cells, ['Invoice number', 'ABCD1234�0007'], 'glyphs mapped to U+0000 must become U+FFFD');
assert.deepEqual(lines.find(l => l.cells[0] === 'Description').cells, ['Description', 'Qty', 'Unit price', 'Tax', 'Amount']);
assert.deepEqual(lines.find(l => l.cells[0].startsWith('Auto')).cells,
    ['Auto recharge extra usage, Team plan', '1', '€450.8172472', '0%', '€450.82'], 'words must be joined, columns split');

const invoice = parseClaudeInvoice_(lines);
assert.deepEqual(invoice, {
    number: 'ABCD1234-0007', date: '2026-10-02', currency: 'EUR', total: 1216.18, items: [
        {description: 'Team plan Standard seat (Oct 2 2026 to Nov 2 2026)', kind: 'seats', tier: 'Standard',
            quantity: 34, unitPrice: 21.04, amount: 715.36},
        {description: 'Remaining time on 1 Premium seat', kind: 'seat_adjustment', tier: 'Premium',
            quantity: 1, unitPrice: 50, amount: 50},
        {description: 'Auto recharge extra usage, Team plan', kind: 'extra_usage', tier: '',
            quantity: 1, unitPrice: 450.8172472, amount: 450.82},
    ]
});

// receipts (attached to the same mails) and foreign documents are ignored
assert.equal(parseClaudeInvoice_([['Receipt'], ['Invoice'], ['Anthropic, PBC']]), null);
assert.equal(parseClaudeInvoice_([['Invoice'], ['Other Corp']]), null);
assert.equal(parseChatgptInvoice_(lines), null, 'Anthropic invoices must not be taken for ChatGPT ones');

// older invoices: label and value merged into a single cell
const merged = lines.map(l => l.cells[0] === 'Invoice number' ? ['Invoice number ' + l.cells[1]] : l.cells);
assert.deepEqual(parseClaudeInvoice_(merged), invoice);

// seat changes: credits end with a lone minus sign, their amount wraps into the following line
const seatChange = parseClaudeInvoice_([
    ['Invoice'], ['Invoice number ABCD1234�0004'], ['Date of issue', 'January 27, 2026'], ['Anthropic, PBC'],
    ['Description', 'Qty', 'Unit price', 'Amount'],
    ['Remaining time on 2 × Team plan - Premium after 28 Jan 2026', '2', '€253.16'],
    ['Jan 27 – Feb 27, 2026'],
    ['Unused time on Team plan - Premium after 28 Jan 2026', '1', '-'],
    ['Jan 27 – Feb 27, 2026', '€126.58'],
    ['Subtotal', '€126.58'], ['Total', '€126.58'], ['Amount due', '€126.58'], ['Page 1 of 1'],
]);
assert.deepEqual(seatChange.items.map(i => [i.kind, i.tier, i.quantity, i.amount, i.description]), [
    ['seat_adjustment', 'Premium', 2, 253.16, 'Remaining time on 2 × Team plan - Premium after 28 Jan 2026 (Jan 27 – Feb 27, 2026)'],
    ['seat_adjustment', 'Premium', 1, -126.58, 'Unused time on Team plan - Premium after 28 Jan 2026 (Jan 27 – Feb 27, 2026)'],
]);
assert.equal(seatChange.number, 'ABCD1234-0004');

// later seat changes: the credit's minus sign lacks a character mapping (U+FFFD), but stays in the amount cell
const seatChange2 = parseClaudeInvoice_([
    ['Invoice'], ['Invoice number', 'ABCD1234�0036'], ['Date of issue', 'April 1, 2026'], ['Anthropic, PBC'],
    ['Description', 'Qty', 'Unit price', 'Amount'],
    ['Remaining time on 12 × Team plan - Premium after 01 Apr 2026', '12', '€1,060.37'], ['Apr 1�Apr 27, 2026'],
    ['Remaining time on 35 × Team plan - Standard after 01 Apr 2026', '35', '€618.37'], ['Apr 1�Apr 27, 2026'],
    ['Unused time on 11 × Team plan - Premium after 01 Apr 2026', '11', '�€972.01'], ['Apr 1�Apr 27, 2026'],
    ['Unused time on 36 × Team plan - Standard after 01 Apr 2026', '36', '�€636.04'], ['Apr 1�Apr 27, 2026'],
    ['Subtotal', '€70.69'], ['Total', '€70.69'], ['Amount due', '€70.69'], ['Page 1 of 1'],
]);
assert.deepEqual(seatChange2.items.map(i => i.amount), [1060.37, 618.37, -972.01, -636.04]);
assert.deepEqual(parseMoney_('�€972.01'), {amount: -972.01, currency: 'EUR'});

// line items not adding up to the subtotal indicate a changed layout
const broken = lines.map(l => l.cells).filter(c => !c[0].startsWith('Remaining'));
assert.throws(() => parseClaudeInvoice_(broken), /line items sum up to/);


// ChatGPT Business invoices: same Stripe layout, German VAT, line items before tax
const chatgptHead = [
    ['Invoice'], ['Invoice number WXYZ5678�0001'], ['Date of issue', 'October 13, 2026'], ['Date due', 'October 13, 2026'],
    ['OpenAI Ireland Limited', 'Bill to'], ['€493.99 due October 13, 2026'], ['Pay online'],
    ['Description', 'Qty', 'Unit price', 'Tax', 'Amount'],
];
const chatgptSeats = parseChatgptInvoice_(chatgptHead.concat([
    ['ChatGPT Business Premium Subscription (per seat)', '3', '€109.24', '19%', '€327.72'], ['Oct 13�Nov 13, 2026'],
    ['ChatGPT Business Subscription (per seat)', '4', '€21.85', '19%', '€87.40'], ['Oct 13�Nov 13, 2026'],
    ['Subtotal', '€415.12'], ['Total excluding tax', '€415.12'], ['VAT - Germany �19% on €415.12�', '€78.87'],
    ['Total', '€493.99'], ['Amount due', '€493.99'], ['WXYZ5678�0001 · €493.99 due October 13, 2026', 'Page 1 of 1'],
]));
assert.deepEqual(chatgptSeats, {
    number: 'WXYZ5678-0001', date: '2026-10-13', currency: 'EUR', total: 493.99, items: [
        {description: 'ChatGPT Business Premium Subscription (per seat) (Oct 13�Nov 13, 2026)', kind: 'seats',
            tier: 'Premium', quantity: 3, unitPrice: 109.24, amount: 327.72},
        {description: 'ChatGPT Business Subscription (per seat) (Oct 13�Nov 13, 2026)', kind: 'seats',
            tier: 'Standard', quantity: 4, unitPrice: 21.85, amount: 87.4},
    ]
});
assert.equal(parseClaudeInvoice_(chatgptHead.concat([['Subtotal', '€0.00'], ['Total', '€0.00']])), null,
    'ChatGPT invoices must not be taken for Anthropic ones');

// ChatGPT seat changes: no unit price, the credit's minus sign either lacks a mapping or wraps with the amount
const chatgptChange = parseChatgptInvoice_(chatgptHead.concat([
    ['Remaining time on 3 × ChatGPT Business Subscription after 25 Oct 2026', '3', '19%', '€40.50'], ['Oct 25�Nov 13, 2026'],
    ['Unused time on 2 × ChatGPT Business Subscription after 25 Oct 2026', '2', '19%', '-'], ['Oct 25�Nov 13, 2026', '€27.00'],
    ['Remaining time on 2 × ChatGPT Business Premium Subscription after 25 Oct 2026', '2', '19%', '€110.00'], ['Oct 25�Nov 13, 2026'],
    ['Unused time on ChatGPT Business Premium Subscription after 25 Oct 2026', '1', '19%', '�€55.00'], ['Oct 25�Nov 13, 2026'],
    ['Subtotal', '€68.50'], ['Total excluding tax', '€68.50'], ['VAT - Germany �19% on €68.50�', '€13.02'],
    ['Total', '€81.52'], ['Amount due', '€81.52'],
]));
assert.deepEqual(chatgptChange.items.map(i => [i.kind, i.tier, i.quantity, i.amount]), [
    ['seat_adjustment', 'Standard', 3, 40.5],
    ['seat_adjustment', 'Standard', 2, -27],
    ['seat_adjustment', 'Premium', 2, 110],
    ['seat_adjustment', 'Premium', 1, -55],
]);
assert.equal(chatgptChange.total, 81.52);

assert.equal(parseInvoiceDate_('September 30, 2026'), '2026-09-30');
assert.equal(parseInvoiceDate_('1 Oct 2026'), '2026-10-01');
assert.equal(parseInvoiceDate_('February 30, 2026'), null);
assert.deepEqual(parseMoney_('-€1,234.5'), {amount: -1234.5, currency: 'EUR'});
assert.deepEqual(parseMoney_('$12.00'), {amount: 12, currency: 'USD'});
assert.equal(parseMoney_('0%'), null);


// static data rows of a month from invoice line items
const items = [
    {date: '2026-09-30', invoice: 'A-1', kind: 'extra_usage', tier: '', quantity: 1, amount_eur: 450.82},
    {date: '2026-10-01', invoice: 'A-2', kind: 'seats', tier: 'Standard', quantity: 34, amount_eur: 715.36},
    {date: '2026-10-01', invoice: 'A-2', kind: 'seats', tier: 'Premium', quantity: 16, amount_eur: 1683.68},
    {date: '2026-10-03', invoice: 'A-3', kind: 'extra_usage', tier: '', quantity: 1, amount_eur: 100.10},
    {date: '2026-10-03', invoice: 'A-4', kind: 'extra_usage', tier: '', quantity: 1, amount_eur: 200.20},
    {date: '2026-10-05', invoice: 'A-5', kind: 'seat_adjustment', tier: 'Premium', quantity: 1, amount_eur: 50},
    {date: '2026-10-09', invoice: 'A-6', kind: 'seats', tier: 'Premium', quantity: 17, amount_eur: 1788.91},
];
assert.deepEqual(staticRowsFromInvoices_(items, 10), [
    {type: 'Premium', count: 17, cost: 105.23, note: 'Auto: from invoice A-6 of 2026-10-09.'},
    {type: 'Standard', count: 34, cost: 21.04, note: 'Auto: from invoice A-2 of 2026-10-01.'},
    {type: 'Extra Usage', count: 1, cost: 300.3, note: 'Auto: sum of 2 invoice(s), the last one A-4 of 2026-10-03.'},
    {type: 'Seat Adjustment', count: 1, cost: 50, note: 'Auto: sum of 1 invoice(s), the last one A-5 of 2026-10-05.'},
]);
assert.deepEqual(staticRowsFromInvoices_(items, 8), []);

// OpenAI mails no invoice PDF but links the Stripe hosted invoice page (plain text and HTML part, each invoice once)
const stripeInvoicePdfEndpoints_ = createTestFunctionWrapper(COST, 'stripeInvoicePdfEndpoints_');
const mailText = 'Total: €10.00  View invoice\n<https://invoice.stripe.com/i/acct_1AbC/live_YWJj-d_EF?s=ap>\n'
    + '<a href="https://invoice.stripe.com/i/acct_1AbC/live_YWJj-d_EF?s=ap&amp;x=1">View invoice</a>'
    + '<a href="https://invoice.stripe.com/i/acct_1AbC/live_Other">2nd</a> <a href="https://stripe.com/i/acct_1/x">no</a>';
assert.deepEqual(stripeInvoicePdfEndpoints_(mailText), [
    'https://invoicedata.stripe.com/invoice_pdf_file_url/acct_1AbC/live_YWJj-d_EF?s=ap',
    'https://invoicedata.stripe.com/invoice_pdf_file_url/acct_1AbC/live_Other',
]);
assert.deepEqual(stripeInvoicePdfEndpoints_(''), []);

// readInvoices_: a mail without PDF attachment, its linked invoice is downloaded from Stripe
const chatgptPdf = buildPdf([
    [30, 60, 'Invoice'],
    [30, 80, 'Invoice number'], [130, 80, 'WXYZ5678-0042'],
    [30, 90, 'Date of issue'], [130, 90, 'March 3, 2026'],
    [30, 120, 'OpenAI Ireland Limited'], [300, 120, 'Bill to'],
    [30, 200, 'Description'], [350, 200, 'Qty'], [420, 200, 'Unit price'], [500, 200, 'Tax'], [550, 200, 'Amount'],
    [30, 215, 'Remaining time on 3 × ChatGPT Business Subscription'], [350, 215, '3'], [500, 215, '0%'], [550, 215, '€30.00'],
    [30, 235, 'Unused time on 2 × ChatGPT Business Subscription'], [350, 235, '2'], [500, 235, '0%'], [550, 235, '-€20.00'],
    [300, 280, 'Subtotal'], [550, 280, '€10.00'],
    [300, 290, 'Total'], [550, 290, '€10.00'],
]);
const readInvoices_ = createTestFunctionWrapper(COST, 'readInvoices_');
const b64 = text => Buffer.from(text).toString('base64url');
const fetched = [];
globalThis.PdfText = PdfText;
globalThis.Utilities = {
    base64DecodeWebSafe: data => [...Buffer.from(data, 'base64url')].map(b => (b << 24) >> 24),  // signed, like GAS
    newBlob: bytes => ({getDataAsString: () => Buffer.from(bytes.map(b => b & 0xff)).toString('utf8')}),
};
globalThis.UrlFetchApp = {
    fetch: url => {
        fetched.push(url);
        const response = (code, body) => ({
            getResponseCode: () => code,
            getContentText: () => String(body),
            getBlob: () => ({getBytes: () => [...body].map(b => (b << 24) >> 24)}),
        });
        if (url.startsWith('https://invoicedata.stripe.com/invoice_pdf_file_url/acct_1AbC/live_YWJj')) {
            return response(200, JSON.stringify({file_url: 'https://files.example/invoice.pdf'}));
        }
        return url === 'https://files.example/invoice.pdf' ? response(200, chatgptPdf) : response(404, 'not found');
    },
};
const linkMail = {payload: {mimeType: 'multipart/alternative', parts: [
    {mimeType: 'text/plain', filename: '', body: {data: b64('View invoice <https://invoice.stripe.com/i/acct_1AbC/live_YWJj?s=ap>')}},
    {mimeType: 'text/html', filename: '', body: {data: b64('<a href="https://invoice.stripe.com/i/acct_1AbC/live_YWJj?s=ap">x</a>')}},
]}};
const gmailMock = message => ({
    getUserMessage: () => message,
    getUserMessageAttachmentBytes: () => { throw new Error('no attachments expected'); },
});
const linked = readInvoices_(gmailMock(linkMail), 'mailbox', 'm1', INVOICE_SOURCES['chatgpt']);
assert.deepEqual(linked.map(i => [i.number, i.date, i.total, i.items.map(it => it.amount)]),
    [['WXYZ5678-0042', '2026-03-03', 10, [30, -20]]]);
assert.deepEqual(fetched, ['https://invoicedata.stripe.com/invoice_pdf_file_url/acct_1AbC/live_YWJj?s=ap',
    'https://files.example/invoice.pdf'], 'each linked invoice must be downloaded once');

// links are not followed when the mail has an invoice PDF attached, a failed download fails the mail
fetched.length = 0;
const attachedMail = {payload: {mimeType: 'multipart/mixed', parts: [linkMail.payload,
    {mimeType: 'application/pdf', filename: 'Invoice-WXYZ5678-0042.pdf', body: {data: chatgptPdf.toString('base64url')}}]}};
assert.equal(readInvoices_(gmailMock(attachedMail), 'mailbox', 'm2', INVOICE_SOURCES['chatgpt']).length, 1);
assert.deepEqual(fetched, []);
const brokenLinkMail = {payload: {mimeType: 'text/plain', filename: '',
    body: {data: b64('https://invoice.stripe.com/i/acct_1AbC/live_Gone1234567890abcdef')}}};
assert.throws(() => readInvoices_(gmailMock(brokenLinkMail), 'mailbox', 'm3', INVOICE_SOURCES['chatgpt']),
    /^Error: HTTP 404 fetching the PDF link of Stripe invoice acct_1AbC\/live_Gone123\.\.\.$/);

// Run a function of the code under test with some of its functions replaced (later declarations win).
function runWithOverrides(functionName, overrides, args) {
    return Function('overrides', 'args', `"use strict"; ${fs.readFileSync(COST)};
        ${Object.keys(overrides).map(name => `function ${name}() { return overrides.${name}(...arguments); }`).join('\n')}
        return ${functionName}(...args);`)(overrides, args);
}

globalThis.Logger = {log: () => {}};

// the invoice ledger records each invoice once and recalculates the months of new invoices
const saved = {appended: [], updated: []};
const ledgerOverrides = {
    readInvoiceLedger_: (spreadsheet, year) => year === 2026
        ? [{date: '2026-01-05', invoice: 'WXYZ5678-0001', provider: 'chatgpt', message_id: 'm0'}] : [],
    appendInvoiceLedger_: (spreadsheet, year, items) => saved.appended.push([year, items.map(i => i.invoice + ' ' + i.amount)]),
    updateStaticDataFromInvoices_: (spreadsheet, provider, year, month, items) => saved.updated.push([provider, year, month, items.length]),
};
const ledgerResult = runWithOverrides('(function(s, p) { const l = openInvoiceLedger_(s, p); l.load(2026); return l; })',
    ledgerOverrides, [{}, 'chatgpt']);
assert.equal(ledgerResult.hasMessage('m0'), true);
ledgerResult.add({number: 'WXYZ5678-0001', date: '2026-01-05', currency: 'EUR', total: 1, items: [{amount: 1}]}, 'm1');
ledgerResult.add(linked[0], 'link');
ledgerResult.add(linked[0], 'link');
assert.equal(ledgerResult.newItemCount(), 2, 'recorded invoices must be skipped by invoice number');
ledgerResult.save();
assert.deepEqual(saved, {appended: [[2026, ['WXYZ5678-0042 30', 'WXYZ5678-0042 -20']]], updated: [['chatgpt', 2026, 3, 3]]});

// importChatgptInvoiceLinks: links from a script property (deleted afterwards), nothing recorded if one fails
const properties = {'AiCost.invoiceImportLinks': ' https://invoice.stripe.com/i/acct_1AbC/live_YWJj?s=pd\n'};
globalThis.PropertiesService = {getScriptProperties: () => ({
    getProperty: name => properties[name] ?? null,
    deleteProperty: name => { delete properties[name]; },
})};
globalThis.SpreadsheetApp = {getActiveSpreadsheet: () => ({})};
saved.appended.length = saved.updated.length = 0;
runWithOverrides('importChatgptInvoiceLinks', ledgerOverrides, []);
assert.deepEqual(saved, {appended: [[2026, ['WXYZ5678-0042 30', 'WXYZ5678-0042 -20']]], updated: [['chatgpt', 2026, 3, 3]]});
assert.deepEqual(properties, {}, 'the links must be deleted after the import');
assert.throws(() => runWithOverrides('importChatgptInvoiceLinks', ledgerOverrides, []), /Set script property AiCost\.invoiceImportLinks/);
properties['AiCost.invoiceImportLinks'] = 'https://invoice.stripe.com/i/acct_1AbC/live_YWJj https://invoice.stripe.com/i/acct_1AbC/live_Gone1234567890';
saved.appended.length = saved.updated.length = 0;
assert.throws(() => runWithOverrides('importChatgptInvoiceLinks', ledgerOverrides, []), /HTTP 404 .* acct_1AbC\/live_Gone123\.\.\.$/);
assert.deepEqual(saved, {appended: [], updated: []});
assert.equal(Object.keys(properties).length, 1, 'the links must be kept if the import fails');

// the links grant access to the invoices: the repository must never contain one
assert.doesNotMatch(fs.readFileSync(COST, 'utf8'), /invoice\.stripe\.com\/i\/acct_[A-Za-z0-9]+\/live_[A-Za-z0-9_-]{20,}/,
    'Stripe invoice links must only be set in the script property, never in the code');

console.log('AI cost invoice tests passed');
