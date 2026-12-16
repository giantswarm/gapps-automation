/**
 * Fetch AI usage and cost statistics from LLM provider APIs and write to a Google Sheet.
 *
 * Supported sources: anthropic, claude-code, openai, chatgpt (ChatGPT workspace usage),
 *                    Claude Team and ChatGPT Business invoices (PDFs attached to or linked in mails of a Gmail mailbox)
 *
 * All costs are written in EUR (we are billed in EUR). Provider APIs report USD, which is
 * converted using the ECB reference rate of the usage day (see Currency.convertCurrency).
 *
 * Seat based (subscription) costs live in the manually maintained Static-Data-<year> sheet.
 * The script keeps the current month's rows present (carrying seat counts and EUR prices forward
 * from the previous month) and fills in the informational EUR->USD reference rate. Seat tiers of
 * the claude.ai Team plan are not exposed by any API. They, and the extra usage of the Team plan, are
 * taken from the invoices Anthropic sends by mail (see fetchInvoices_). Without invoices,
 * user_count must be corrected by hand from the claude.ai members export. ChatGPT workspace seats (provider chatgpt)
 * are carried forward the same way and taken from the ChatGPT Business invoices linked in the mails OpenAI sends.
 *
 * Script Properties:
 *   AiCost.anthropicAdminKey          Anthropic admin API key (for anthropic + claude-code sources)
 *   AiCost.openaiAdminKey             OpenAI admin API key (for openai source)
 *   AiCost.chatgptAdminKey            ChatGPT workspace Admin key (for chatgpt source, created in the Admin Console under
 *                                     Credentials > Admin keys, permission "Enterprise analytics API" Read, i.e. scope
 *                                     enterprise.analytics.usage.read; API Platform admin keys don't work). Only
 *                                     Enterprise workspaces can create Admin keys, on Business the source stays off
 *                                     and ChatGPT costs come from the invoices alone.
 *   AiCost.chatgptWorkspaceId         ChatGPT workspace ID (UUID, shown on chatgpt.com/admin)
 *   AiCost.invoiceMailbox             Mailbox receiving the Claude Team and ChatGPT Business invoices
 *                                     (e.g. automation@example.com, a provider specific alias of it works as well)
 *   AiCost.serviceAccountCredentials  Service account credentials JSON (domain-wide delegation, scope
 *                                     https://mail.google.com/), for reading the invoice mailboxes
 *
 * Managed via: https://github.com/giantswarm/gapps-automation
 */

// --- Section A: Constants & configuration ---

const PROPERTY_PREFIX = 'AiCost.';

/** The trigger handler function to call in time based triggers. */
const TRIGGER_HANDLER_FUNCTION = 'fetchAiCosts';

const ANTHROPIC_ADMIN_KEY_PROP = PROPERTY_PREFIX + 'anthropicAdminKey';
const OPENAI_ADMIN_KEY_PROP = PROPERTY_PREFIX + 'openaiAdminKey';
const CHATGPT_ADMIN_KEY_PROP = PROPERTY_PREFIX + 'chatgptAdminKey';
const CHATGPT_WORKSPACE_ID_PROP = PROPERTY_PREFIX + 'chatgptWorkspaceId';

const COLUMNS = [
    'date', 'source', 'record_type', 'model', 'actor',
    'input_tokens', 'output_tokens', 'cache_read_tokens', 'cache_creation_tokens',
    'num_requests', 'cost_eur', 'cost_type', 'sessions', 'metadata',
];

/** Currency all costs are written in. */
const COST_CURRENCY = 'EUR';
/** Currency assumed for provider amounts that do not carry an explicit currency. */
const PROVIDER_DEFAULT_CURRENCY = 'USD';

/** Name prefix of the sheet holding manually maintained seat based costs. */
const STATIC_SHEET_PREFIX = 'Static-Data-';
/** Header of the static data sheet (created if the sheet is missing). */
const STATIC_COLUMNS = ['month', 'provider', 'user_count', 'type', 'cost_cost_per_seat', 'eur-to-usd'];
/** Providers whose seat rows are carried forward into each new month, with the source to update user_count from. */
const STATIC_CARRY_FORWARD_PROVIDERS = {
    'claude-code': 'the claude.ai members export (Seat Tier column)',
    'chatgpt': 'the ChatGPT workspace members (chatgpt.com/admin)',
};
/** Prefix of cell notes written by the script (cells with other, manual notes are never overwritten). */
const STATIC_AUTO_NOTE_PREFIX = 'Auto:';
/** Static data type of the Team plan extra usage (monthly sum of the invoices, user_count 1). */
const STATIC_EXTRA_USAGE_TYPE = 'Extra Usage';
/** Static data type of prorated seat charges and credits (monthly sum of the invoices, user_count 1). */
const STATIC_SEAT_ADJUSTMENT_TYPE = 'Seat Adjustment';
/** Static data types summed up from invoices, which are never carried forward into a new month. */
const STATIC_INVOICE_TYPES = [STATIC_EXTRA_USAGE_TYPE, STATIC_SEAT_ADJUSTMENT_TYPE];

const INVOICE_MAILBOX_PROP = PROPERTY_PREFIX + 'invoiceMailbox';
const SERVICE_ACCOUNT_CREDENTIALS_PROP = PROPERTY_PREFIX + 'serviceAccountCredentials';
/** Gmail search expression selecting candidate invoice mails (sent by Stripe on behalf of Anthropic, each with
 *  an Invoice-<number>.pdf and a Receipt-<number>.pdf attachment). Anthropic, PBC sends them from
 *  invoice+statements@mail.anthropic.com, Anthropic Ireland, Limited from an invoice+statements+acct_...@stripe.com
 *  address. Broad on purpose, parseInvoice_ ignores PDFs not issued by Anthropic. */
const CLAUDE_INVOICE_SEARCH = '{from:invoice+statements@mail.anthropic.com from:stripe.com} has:attachment filename:pdf';
/** Gmail search expression selecting candidate ChatGPT Business invoice mails. OpenAI attaches no PDF: its mails
 *  ("You added new seats ...", "Your ChatGPT Business subscription was billed") link the Stripe hosted invoice page,
 *  whose PDF is downloaded (see readInvoices_). Gmail doesn't index links, so every mail of OpenAI is read, mails
 *  without invoice are skipped. Invoices forwarded as PDF attachments are found by a backfill search expression. */
const CHATGPT_INVOICE_SEARCH = 'from:openai.com';
/** Link to a Stripe hosted invoice page in a mail body, like https://invoice.stripe.com/i/acct_123/live_abc?s=ap
 *  (group 1: account and invoice token, group 2: query). */
const STRIPE_INVOICE_LINK = /https:\/\/invoice\.stripe\.com\/i\/(acct_[A-Za-z0-9]+\/[A-Za-z0-9_-]+)(\?[^\s"'<>)\]]*)?/g;
/** Endpoint the download button of a Stripe hosted invoice page calls (undocumented): answers {"file_url": ...}, a
 *  short lived link to the invoice PDF. Append the account and invoice token (and query) of the hosted invoice link. */
const STRIPE_INVOICE_PDF_ENDPOINT = 'https://invoicedata.stripe.com/invoice_pdf_file_url/';
/** Name prefix of the sheets listing every parsed invoice line item (one sheet per invoice year). */
const INVOICE_SHEET_PREFIX = 'Invoices-';
/** Columns of the Invoices-<year> sheets. provider was added later, rows without one are claude-code. */
const INVOICE_COLUMNS = ['date', 'invoice', 'kind', 'tier', 'description', 'quantity', 'unit_price', 'amount',
    'currency', 'amount_eur', 'message_id', 'provider'];
/** Provider of Invoices-<year> rows written before the provider column existed. */
const INVOICE_LEGACY_PROVIDER = 'claude-code';

/** Subscriptions billed by invoice mails (Stripe generated PDFs), keyed by the Static-Data provider of their seat rows.
 *
 *  issuer:        Pattern a cell of the invoice must match (the PDFs of other vendors are ignored).
 *  search:        Gmail search expression selecting candidate mails (the date range is added).
 *  classify:      Maps a line item description to {kind, tier}, see classifyClaudeInvoiceItem_.
 */
const INVOICE_SOURCES = {
    'claude-code': {
        name: 'Claude Team',
        issuer: /Anthropic/,
        search: CLAUDE_INVOICE_SEARCH,
        classify: classifyClaudeInvoiceItem_,
    },
    'chatgpt': {
        name: 'ChatGPT Business',
        issuer: /OpenAI/,
        search: CHATGPT_INVOICE_SEARCH,
        classify: classifyChatgptInvoiceItem_,
    },
};

const ANTHROPIC_BASE = 'https://api.anthropic.com';
const OPENAI_BASE = 'https://api.openai.com';
/** ChatGPT workspace Admin API (separate from the API Platform at OPENAI_BASE). */
const CHATGPT_BASE = 'https://api.chatgpt.com';

/** Anthropic standard-tier pricing per token (USD). Used to estimate per-model costs from the usage
 *  report (record_type usage, cost_type estimated), as a cross-check of the billed cost report rows.
 *  Cache reads are 0.1x base input (0.025x on Fable 5.1 / Mythos 5.1, 0.05x on Opus 5.5), 5m cache
 *  writes are 1.25x, 1h cache writes are 2x. The 1M context window is billed at standard rates.
 *  Source: https://platform.claude.com/docs/en/about-claude/pricing (checked 2026-10-07)
 */
const ANTHROPIC_PRICING = {
    'claude-fable-5-1':  { input: 10.00 / 1e6, cache_read: 0.25 / 1e6, cache_5m: 12.50 / 1e6, cache_1h: 20.00 / 1e6, output: 50.00 / 1e6 },
    'claude-mythos-5-1': { input: 10.00 / 1e6, cache_read: 0.25 / 1e6, cache_5m: 12.50 / 1e6, cache_1h: 20.00 / 1e6, output: 50.00 / 1e6 },
    'claude-fable-5':    { input: 10.00 / 1e6, cache_read: 1.00 / 1e6, cache_5m: 12.50 / 1e6, cache_1h: 20.00 / 1e6, output: 50.00 / 1e6 },
    'claude-mythos-5':   { input: 10.00 / 1e6, cache_read: 1.00 / 1e6, cache_5m: 12.50 / 1e6, cache_1h: 20.00 / 1e6, output: 50.00 / 1e6 },
    'claude-opus-5-5':   { input:  4.00 / 1e6, cache_read: 0.20 / 1e6, cache_5m:  5.00 / 1e6, cache_1h:  8.00 / 1e6, output: 20.00 / 1e6 },
    'claude-opus-5':     { input:  5.00 / 1e6, cache_read: 0.50 / 1e6, cache_5m:  6.25 / 1e6, cache_1h: 10.00 / 1e6, output: 25.00 / 1e6 },
    'claude-opus-4-8':   { input:  5.00 / 1e6, cache_read: 0.50 / 1e6, cache_5m:  6.25 / 1e6, cache_1h: 10.00 / 1e6, output: 25.00 / 1e6 },
    'claude-opus-4-7':   { input:  5.00 / 1e6, cache_read: 0.50 / 1e6, cache_5m:  6.25 / 1e6, cache_1h: 10.00 / 1e6, output: 25.00 / 1e6 },
    'claude-opus-4-6':   { input:  5.00 / 1e6, cache_read: 0.50 / 1e6, cache_5m:  6.25 / 1e6, cache_1h: 10.00 / 1e6, output: 25.00 / 1e6 },
    'claude-opus-4-5':   { input:  5.00 / 1e6, cache_read: 0.50 / 1e6, cache_5m:  6.25 / 1e6, cache_1h: 10.00 / 1e6, output: 25.00 / 1e6 },
    'claude-opus-4-1':   { input: 15.00 / 1e6, cache_read: 1.50 / 1e6, cache_5m: 18.75 / 1e6, cache_1h: 30.00 / 1e6, output: 75.00 / 1e6 },
    'claude-opus-4':     { input: 15.00 / 1e6, cache_read: 1.50 / 1e6, cache_5m: 18.75 / 1e6, cache_1h: 30.00 / 1e6, output: 75.00 / 1e6 },
    'claude-sonnet-5-5': { input:  2.00 / 1e6, cache_read: 0.20 / 1e6, cache_5m:  2.50 / 1e6, cache_1h:  4.00 / 1e6, output: 10.00 / 1e6 },
    'claude-sonnet-5':   { input:  2.00 / 1e6, cache_read: 0.20 / 1e6, cache_5m:  2.50 / 1e6, cache_1h:  4.00 / 1e6, output: 10.00 / 1e6 },
    'claude-sonnet-4-6': { input:  3.00 / 1e6, cache_read: 0.30 / 1e6, cache_5m:  3.75 / 1e6, cache_1h:  6.00 / 1e6, output: 15.00 / 1e6 },
    'claude-sonnet-4-5': { input:  3.00 / 1e6, cache_read: 0.30 / 1e6, cache_5m:  3.75 / 1e6, cache_1h:  6.00 / 1e6, output: 15.00 / 1e6 },
    'claude-sonnet-4':   { input:  3.00 / 1e6, cache_read: 0.30 / 1e6, cache_5m:  3.75 / 1e6, cache_1h:  6.00 / 1e6, output: 15.00 / 1e6 },
    'claude-haiku-4-5':  { input:  1.00 / 1e6, cache_read: 0.10 / 1e6, cache_5m:  1.25 / 1e6, cache_1h:  2.00 / 1e6, output:  5.00 / 1e6 },
    'claude-haiku-3-5':  { input:  0.80 / 1e6, cache_read: 0.08 / 1e6, cache_5m:  1.00 / 1e6, cache_1h:  1.60 / 1e6, output:  4.00 / 1e6 },
};

/** OpenAI standard-tier pricing per token (USD). Used to estimate per-model costs
 *  from the usage endpoint, since the costs endpoint has no model breakdown.
 *  Source: https://developers.openai.com/api/docs/pricing
 */
const OPENAI_PRICING = {
    'gpt-5':        { input: 1.25 / 1e6, cached: 0.125 / 1e6, output: 10.00 / 1e6 },
    'gpt-5-mini':   { input: 0.25 / 1e6, cached: 0.025 / 1e6, output: 2.00  / 1e6 },
    'gpt-5.1':      { input: 1.25 / 1e6, cached: 0.125 / 1e6, output: 10.00 / 1e6 },
    'gpt-4.1':      { input: 2.00 / 1e6, cached: 0.50  / 1e6, output: 8.00  / 1e6 },
    'gpt-4.1-mini': { input: 0.40 / 1e6, cached: 0.10  / 1e6, output: 1.60  / 1e6 },
    'gpt-4.1-nano': { input: 0.10 / 1e6, cached: 0.025 / 1e6, output: 0.40  / 1e6 },
    'o3':           { input: 2.00 / 1e6, cached: 0.50  / 1e6, output: 8.00  / 1e6 },
    'o3-mini':      { input: 1.10 / 1e6, cached: 0.275 / 1e6, output: 4.40  / 1e6 },
    'o4-mini':      { input: 1.10 / 1e6, cached: 0.275 / 1e6, output: 4.40  / 1e6 },
};


// --- Section B: Entry points ---

/** Main entry point. Fetches cost data for the current UTC day and writes to the configured sheet.
 *
 * Existing rows for the fetched dates are replaced (de-duplicated), all other rows are preserved.
 */
function fetchAiCosts() {
    const endDate = defaultEndDate_();
    // Query the last 7 days to account for reporting delays in analytics/cost
    // APIs.  Rows are de-duplicated by (date, source).
    const d = new Date(toIso8601_(defaultStartDate_()));
    d.setUTCDate(d.getUTCDate() - 6);
    const startDate = d.toISOString().slice(0, 10);

    fetchAiCostsForRange_(startDate, endDate);
}

function backfillAiCosts(startDate, endDate) {
    if (!startDate || !endDate) {
        throw new Error('startDate and endDate are required (YYYY-MM-DD, endDate exclusive)');
    }
    fetchAiCostsForRange_(startDate, endDate);
}

function fetchAiCostsForRange_(startDate, endDate) {

    const props = getScriptProperties_();
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    const anthropicKey = props.getProperty(ANTHROPIC_ADMIN_KEY_PROP) || '';
    const openaiKey = props.getProperty(OPENAI_ADMIN_KEY_PROP) || '';

    Logger.log('Fetching AI costs for %s to %s', startDate, endDate);

    const rows = [];
    let firstError = null;

    // Anthropic API usage + costs
    if (anthropicKey) {
        try {
            Logger.log('Fetching anthropic...');
            const anthropicRows = fetchAnthropicUsage_(anthropicKey, startDate, endDate)
                .concat(fetchAnthropicCosts_(anthropicKey, startDate, endDate));
            rows.push(...anthropicRows);
            Logger.log('  anthropic: %s rows', anthropicRows.length);
        } catch (e) {
            Logger.log('Failed to fetch anthropic: %s', e.message);
            firstError = firstError || e;
        }
    } else {
        Logger.log('Skipping anthropic: %s not set', ANTHROPIC_ADMIN_KEY_PROP);
    }

    // Claude Code usage (uses Anthropic key)
    if (anthropicKey) {
        try {
            Logger.log('Fetching claude-code...');
            const ccRows = fetchClaudeCodeUsage_(anthropicKey, startDate, endDate);
            rows.push(...ccRows);
            Logger.log('  claude-code: %s rows', ccRows.length);
        } catch (e) {
            Logger.log('Failed to fetch claude-code: %s', e.message);
            firstError = firstError || e;
        }
    } else {
        Logger.log('Skipping claude-code: %s not set', ANTHROPIC_ADMIN_KEY_PROP);
    }

    // OpenAI usage + costs
    if (openaiKey) {
        try {
            Logger.log('Fetching openai...');
            const openaiRows = fetchOpenaiUsage_(openaiKey, startDate, endDate)
                .concat(fetchOpenaiCosts_(openaiKey, startDate, endDate));
            rows.push(...openaiRows);
            Logger.log('  openai: %s rows', openaiRows.length);
        } catch (e) {
            Logger.log('Failed to fetch openai: %s', e.message);
            firstError = firstError || e;
        }
    } else {
        Logger.log('Skipping openai: %s not set', OPENAI_ADMIN_KEY_PROP);
    }

    // ChatGPT workspace usage (ChatGPT, Codex and Work, billed via the ChatGPT subscription)
    const chatgptKey = props.getProperty(CHATGPT_ADMIN_KEY_PROP) || '';
    const chatgptWorkspaceId = props.getProperty(CHATGPT_WORKSPACE_ID_PROP) || '';
    if (chatgptKey && chatgptWorkspaceId) {
        try {
            Logger.log('Fetching chatgpt...');
            const chatgptRows = fetchChatgptUsage_(chatgptKey, chatgptWorkspaceId, startDate, endDate);
            rows.push(...chatgptRows);
            Logger.log('  chatgpt: %s rows', chatgptRows.length);
        } catch (e) {
            Logger.log('Failed to fetch chatgpt: %s', e.message);
            firstError = firstError || e;
        }
    } else {
        Logger.log('Skipping chatgpt: %s or %s not set', CHATGPT_ADMIN_KEY_PROP, CHATGPT_WORKSPACE_ID_PROP);
    }

    // Collect (date, source) keys present in fetched data for targeted dedup
    const fetchedKeys = new Set();
    for (const row of rows) {
        fetchedKeys.add(row.date + '|' + row.source);
    }

    if (rows.length > 0) {
        rows.sort(function(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
        appendToSheet_(spreadsheet, rows, fetchedKeys);
    }

    // Seat based costs (static data): keep the current month's rows and exchange rate up to date
    try {
        updateStaticData_(spreadsheet);
    } catch (e) {
        Logger.log('Failed to update static data: %s', e.message);
        firstError = firstError || e;
    }

    // Claude Team and ChatGPT Business invoices (seats + extra usage), after the static data rows of the month exist
    const invoiceMailbox = props.getProperty(INVOICE_MAILBOX_PROP) || '';
    if (!invoiceMailbox) {
        Logger.log('Skipping invoices: %s not set', INVOICE_MAILBOX_PROP);
    }
    for (const provider of invoiceMailbox ? Object.keys(INVOICE_SOURCES) : []) {
        const source = INVOICE_SOURCES[provider];
        try {
            Logger.log('Fetching %s invoices from %s...', source.name, invoiceMailbox);
            fetchInvoices_(spreadsheet, provider, invoiceMailbox, startDate, endDate);
        } catch (e) {
            Logger.log('Failed to fetch %s invoices: %s', source.name, e.message);
            firstError = firstError || e;
        }
    }

    Logger.log('Done. %s total new rows.', rows.length);

    if (firstError) {
        throw firstError;
    }
}


/** Import the Claude Team invoices of a date range (e.g. from another mailbox the invoices were sent to before).
 *
 * @param {string} startDate First invoice day (YYYY-MM-DD).
 * @param {string} endDate Day after the last invoice day (YYYY-MM-DD, exclusive).
 * @param {undefined|string} mailbox Optional mailbox to search instead of the configured AiCost.invoiceMailbox.
 * @param {undefined|string} searchExpression Optional Gmail search expression replacing the source's one
 *                                            (e.g. 'filename:Invoice-ABCD1234' for invoices forwarded by someone).
 */
function backfillClaudeInvoices(startDate, endDate, mailbox, searchExpression) {
    backfillInvoices_('claude-code', startDate, endDate, mailbox, searchExpression);
}


/** Import the ChatGPT Business invoices of a date range, see backfillClaudeInvoices.
 *
 */
function backfillChatgptInvoices(startDate, endDate, mailbox, searchExpression) {
    backfillInvoices_('chatgpt', startDate, endDate, mailbox, searchExpression);
}


function backfillInvoices_(provider, startDate, endDate, mailbox, searchExpression) {
    if (!startDate || !endDate) {
        throw new Error('startDate and endDate are required (YYYY-MM-DD, endDate exclusive)');
    }
    const effectiveMailbox = mailbox || getScriptProperties_().getProperty(INVOICE_MAILBOX_PROP);
    if (!effectiveMailbox) {
        throw new Error('No mailbox given and ' + INVOICE_MAILBOX_PROP + ' not set');
    }
    fetchInvoices_(SpreadsheetApp.getActiveSpreadsheet(), provider, effectiveMailbox, startDate, endDate, searchExpression);
}


/** Throwaway: script property listing the links of ChatGPT Business invoices to import (see importChatgptInvoiceLinks),
 *  separated by white space. Set it only in the project settings, never in code: each link grants access to its invoice. */
const INVOICE_IMPORT_LINKS_PROP = PROPERTY_PREFIX + 'invoiceImportLinks';

/** Throwaway: import the ChatGPT Business invoices linked in AiCost.invoiceImportLinks.
 *
 *  For the monthly renewal invoices OpenAI mailed elsewhere than AiCost.invoiceMailbox. Their links are the "View invoice
 *  online" link of the PDF or the "View invoice" link of OpenAI's mail (https://invoice.stripe.com/i/acct_.../live_...).
 *  All invoices are downloaded and parsed before any is recorded, invoices already recorded are skipped by invoice
 *  number. The property is deleted afterwards. Remove once done. */
function importChatgptInvoiceLinks() {
    const props = getScriptProperties_();
    const text = props.getProperty(INVOICE_IMPORT_LINKS_PROP) || '';
    const urls = stripeInvoicePdfEndpoints_(text);
    if (!urls.length) {
        throw new Error('Set script property ' + INVOICE_IMPORT_LINKS_PROP + ' to the Stripe invoice links first');
    }
    const source = INVOICE_SOURCES['chatgpt'];
    const invoices = urls.map(function(url) {
        const invoice = parseInvoice_(PdfText.extractLines(fetchStripeInvoicePdf_(url)), source);
        if (!invoice) {
            throw new Error('Not a ' + source.name + ' invoice: Stripe invoice ' + stripeInvoiceLabel_(url));
        }
        return invoice;
    });

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const ledger = openInvoiceLedger_(spreadsheet, 'chatgpt');
    invoices.forEach(function(invoice) { ledger.add(invoice, 'link'); });
    Logger.log('  %s invoices: %s links, %s new line items', source.name, urls.length, ledger.newItemCount());
    ledger.save();
    props.deleteProperty(INVOICE_IMPORT_LINKS_PROP);
}


/** Ensure the current month's seat rows exist in Static-Data-<year> and refresh their exchange rate. */
function updateStaticData() {
    updateStaticData_(SpreadsheetApp.getActiveSpreadsheet());
}


/** Uninstall triggers. */
function uninstall() {
    TriggerUtil.uninstall(TRIGGER_HANDLER_FUNCTION);
}


/** Install periodic execution trigger. */
function install(delayMinutes) {
    TriggerUtil.install(TRIGGER_HANDLER_FUNCTION, delayMinutes);
}


/** Allow setting properties. */
function setProperties(properties, deleteAllOthers) {
    TriggerUtil.setProperties(properties, deleteAllOthers);
}


// --- Section C: Utility functions ---

function getScriptProperties_() {
    return PropertiesService.getScriptProperties();
}

function defaultStartDate_() {
    return new Date().toISOString().slice(0, 10);
}

function defaultEndDate_() {
    const d = new Date();
    d.setUTCDate(d.getUTCDate() + 1);
    return d.toISOString().slice(0, 10);
}

function toIso8601_(dateStr) {
    return dateStr + 'T00:00:00Z';
}

function toUnixSeconds_(dateStr) {
    return Math.floor(new Date(toIso8601_(dateStr)).getTime() / 1000);
}

/** Build a row object with defaults for all columns. Only non-default fields need to be passed. */
function makeRow_(fields) {
    return {
        date: '', source: '', record_type: '', model: '', actor: '',
        input_tokens: 0, output_tokens: 0, cache_read_tokens: 0, cache_creation_tokens: 0,
        num_requests: 0, cost_eur: 0, cost_type: '', sessions: 0, metadata: '',
        ...fields,
    };
}

function dateRange_(start, end) {
    const dates = [];
    const cur = new Date(toIso8601_(start));
    const stop = new Date(toIso8601_(end));
    while (cur < stop) {
        dates.push(cur.toISOString().slice(0, 10));
        cur.setUTCDate(cur.getUTCDate() + 1);
    }
    return dates;
}


/** Convert a provider reported amount to COST_CURRENCY at the reference rate of the given day.
 *
 * @param {number} amount The amount as reported by the provider.
 * @param {string} currency ISO 4217 code of the amount (falls back to PROVIDER_DEFAULT_CURRENCY).
 * @param {string} date Usage day (YYYY-MM-DD) whose exchange rate to apply.
 * @return {number} The amount in COST_CURRENCY (not rounded).
 */
function toCostCurrency_(amount, currency, date) {
    const value = +amount || 0;
    if (value === 0) return 0;
    return Currency.convertCurrency(currency || PROVIDER_DEFAULT_CURRENCY, COST_CURRENCY, value, date);
}


/** Estimate cost in COST_CURRENCY from token counts using the ANTHROPIC_PRICING table (USD list
 *  prices, converted at the reference rate of the usage day).
 *  Returns 0 if the model is not in the table.
 *  Model IDs like "claude-sonnet-4-5-20250929" (date suffix) or "claude-opus-4-8[1m]"
 *  (long-context suffix) are matched by stripping the suffix.
 */
function estimateAnthropicCost_(date, model, inputTokens, cacheReadTokens, cache5mTokens, cache1hTokens, outputTokens) {
    const base = (model || '').replace(/\[1m\]$/, '').replace(/-\d{8}$/, '');
    const p = ANTHROPIC_PRICING[base];
    if (!p) return 0;
    const usd = (inputTokens * p.input) + (cacheReadTokens * p.cache_read)
        + (cache5mTokens * p.cache_5m) + (cache1hTokens * p.cache_1h)
        + (outputTokens * p.output);
    return toCostCurrency_(usd, 'USD', date);
}


/** Estimate cost in COST_CURRENCY from token counts using the OPENAI_PRICING table (USD list
 *  prices, converted at the reference rate of the usage day).
 *  Returns 0 if the model is not in the table.
 *  Model IDs like "gpt-5.1-2025-11-13" are matched by stripping the date suffix.
 */
function estimateOpenaiCost_(date, model, inputTokens, cachedTokens, outputTokens) {
    const base = (model || '').replace(/-\d{4}-\d{2}-\d{2}$/, '');
    const p = OPENAI_PRICING[base];
    if (!p) return 0;
    const usd = (inputTokens * p.input) + (cachedTokens * p.cached) + (outputTokens * p.output);
    return toCostCurrency_(usd, 'USD', date);
}


// --- Section D: Generic paginated fetch ---

function fetchAllPages_(url, headers, parsePageFn, buildNextUrlFn) {
    const allItems = [];
    let currentUrl = url;

    while (currentUrl) {
        Logger.log('  GET %s', currentUrl.replace(/key=[^&]+/, 'key=***'));

        let response;
        for (let attempt = 0; attempt < 3; attempt++) {
            response = UrlFetchApp.fetch(currentUrl, {
                method: 'get',
                headers: headers,
                muteHttpExceptions: true,
            });

            if (response.getResponseCode() === 429) {
                const retryAfter = parseInt(response.getHeaders()['retry-after'] || '5', 10);
                Logger.log('  Rate limited, retrying after %ss...', retryAfter);
                Utilities.sleep(retryAfter * 1000);
                continue;
            }
            break;
        }

        const code = response.getResponseCode();
        if (code < 200 || code >= 300) {
            throw new Error('HTTP ' + code + ' from ' + currentUrl + ': '
                + response.getContentText().substring(0, 500));
        }

        const json = JSON.parse(response.getContentText());
        const items = parsePageFn(json);
        allItems.push(...items);

        currentUrl = buildNextUrlFn(json);
    }

    return allItems;
}


// --- Section E: Anthropic API source ---

function anthropicHeaders_(apiKey) {
    return {
        'x-api-key': apiKey,
        'anthropic-version': '2023-06-01',
    };
}

function fetchAnthropicUsage_(apiKey, startDate, endDate) {
    const url = ANTHROPIC_BASE + '/v1/organizations/usage_report/messages'
        + '?starting_at=' + toIso8601_(startDate)
        + '&ending_at=' + toIso8601_(endDate)
        + '&bucket_width=1d&group_by[]=model';

    return fetchAllPages_(url, anthropicHeaders_(apiKey),
        function(json) {
            const rows = [];
            for (const bucket of json.data || []) {
                const date = (bucket.starting_at || '').slice(0, 10);
                for (const result of bucket.results || []) {
                    const inputTok = result.uncached_input_tokens || 0;
                    const outputTok = result.output_tokens || 0;
                    const cacheReadTok = result.cache_read_input_tokens || 0;
                    const cache5mTok = result.cache_creation?.ephemeral_5m_input_tokens || 0;
                    const cache1hTok = result.cache_creation?.ephemeral_1h_input_tokens || 0;
                    rows.push(makeRow_({
                        date: date, source: 'anthropic', record_type: 'usage',
                        model: result.model || '',
                        input_tokens: inputTok,
                        output_tokens: outputTok,
                        cache_read_tokens: cacheReadTok,
                        cache_creation_tokens: cache5mTok + cache1hTok,
                        cost_eur: estimateAnthropicCost_(date, result.model, inputTok, cacheReadTok, cache5mTok, cache1hTok, outputTok),
                        cost_type: 'estimated',
                    }));
                }
            }
            return rows;
        },
        function(json) { return json.has_more ? url + '&page=' + encodeURIComponent(json.next_page) : null; }
    );
}

/** Fetch actual (billed) Anthropic costs, one row per (day, model, cost_type).
 *
 * Grouping by description makes the API return one item per model and token type (input, output, cache ...);
 * these are summed into a single row, keeping the per token type breakdown (EUR) in the metadata column.
 */
function fetchAnthropicCosts_(apiKey, startDate, endDate) {
    const url = ANTHROPIC_BASE + '/v1/organizations/cost_report'
        + '?starting_at=' + toIso8601_(startDate)
        + '&ending_at=' + toIso8601_(endDate)
        + '&bucket_width=1d&limit=31&group_by[]=description';

    return fetchAllPages_(url, anthropicHeaders_(apiKey),
        function(json) {
            const rows = [];
            for (const bucket of json.data || []) {
                const date = (bucket.starting_at || '').slice(0, 10);
                const byKey = new Map();
                for (const result of bucket.results || []) {
                    const model = result.model || '';
                    const costType = result.cost_type || '';
                    const key = model + '|' + costType;
                    let row = byKey.get(key);
                    if (!row) {
                        row = makeRow_({date: date, source: 'anthropic', record_type: 'cost', model: model, cost_type: costType});
                        row.breakdown = {};
                        byKey.set(key, row);
                    }
                    const eur = toCostCurrency_(parseFloat(result.amount || '0') / 100, result.currency, date);
                    const detail = result.token_type || result.description || 'other';
                    row.cost_eur += eur;
                    row.breakdown[detail] = (row.breakdown[detail] || 0) + eur;
                }
                for (const row of byKey.values()) {
                    for (const detail of Object.keys(row.breakdown)) {
                        row.breakdown[detail] = SheetUtil.round(row.breakdown[detail], 4);
                    }
                    row.metadata = JSON.stringify(row.breakdown);
                    delete row.breakdown;
                    rows.push(row);
                }
            }
            return rows;
        },
        function(json) { return json.has_more ? url + '&page=' + encodeURIComponent(json.next_page) : null; }
    );
}


// --- Section F: Claude Code source ---

function fetchClaudeCodeUsage_(apiKey, startDate, endDate) {
    const allRows = [];
    const days = dateRange_(startDate, endDate);

    for (const day of days) {
        Logger.log('  Claude Code: fetching day %s', day);
        const ccUrl = ANTHROPIC_BASE + '/v1/organizations/usage_report/claude_code?starting_at=' + day + '&limit=1000';
        const dayRows = fetchAllPages_(
            ccUrl,
            anthropicHeaders_(apiKey),
            function(json) {
                const rows = [];
                for (const record of json.data || []) {
                    const actor = record.actor?.type === 'user_actor'
                        ? record.actor?.email_address || ''
                        : record.actor?.api_key_name || '';
                    const core = record.core_metrics || {};
                    const meta = {
                        lines_added: core.lines_of_code?.added ?? null,
                        lines_removed: core.lines_of_code?.removed ?? null,
                        commits: core.commits_by_claude_code ?? null,
                        pull_requests: core.pull_requests_by_claude_code ?? null,
                        terminal_type: record.terminal_type ?? null,
                        customer_type: record.customer_type ?? null,
                        tool_actions: record.tool_actions ?? null,
                    };

                    for (const mb of record.model_breakdown || []) {
                        const tokens = mb.tokens || {};
                        const costCents = mb.estimated_cost?.amount || 0;
                        const costCurrency = mb.estimated_cost?.currency;
                        rows.push(makeRow_({
                            date: day, source: 'claude-code', record_type: 'usage',
                            model: mb.model || '', actor: actor,
                            input_tokens: tokens.input || 0,
                            output_tokens: tokens.output || 0,
                            cache_read_tokens: tokens.cache_read || 0,
                            cache_creation_tokens: tokens.cache_creation || 0,
                            cost_eur: toCostCurrency_(costCents / 100, costCurrency, day), cost_type: 'tokens',
                            sessions: core.num_sessions || 0,
                            metadata: JSON.stringify(meta),
                        }));
                    }

                    // If no model_breakdown, still emit a row with aggregate data
                    if (!record.model_breakdown || record.model_breakdown.length === 0) {
                        rows.push(makeRow_({
                            date: day, source: 'claude-code', record_type: 'usage',
                            actor: actor,
                            sessions: core.num_sessions || 0,
                            metadata: JSON.stringify(meta),
                        }));
                    }
                }
                return rows;
            },
            function(json) { return json.has_more ? ccUrl + '&page=' + encodeURIComponent(json.next_page) : null; }
        );
        allRows.push(...dayRows);
    }

    return allRows;
}


// --- Section G: OpenAI source ---

function fetchOpenaiUsage_(apiKey, startDate, endDate) {
    const url = OPENAI_BASE + '/v1/organization/usage/completions'
        + '?start_time=' + toUnixSeconds_(startDate)
        + '&end_time=' + toUnixSeconds_(endDate)
        + '&bucket_width=1d&group_by[]=model';

    return fetchAllPages_(url,
        {'Authorization': 'Bearer ' + apiKey, 'Content-Type': 'application/json'},
        function(json) {
            const rows = [];
            for (const bucket of json.data || []) {
                for (const result of bucket.results || []) {
                    const inputTok = result.input_tokens || 0;
                    const cachedTok = result.input_cached_tokens || 0;
                    const outputTok = result.output_tokens || 0;
                    const date = new Date((bucket.start_time || 0) * 1000).toISOString().slice(0, 10);
                    rows.push(makeRow_({
                        date: date,
                        source: 'openai', record_type: 'usage',
                        model: result.model || '',
                        input_tokens: inputTok,
                        output_tokens: outputTok,
                        cache_read_tokens: cachedTok,
                        num_requests: result.num_model_requests || 0,
                        cost_eur: estimateOpenaiCost_(date, result.model, inputTok, cachedTok, outputTok),
                        cost_type: 'estimated',
                    }));
                }
            }
            return rows;
        },
        function(json) { return json.has_more && json.next_page ? url + '&page=' + encodeURIComponent(json.next_page) : null; }
    );
}

function fetchOpenaiCosts_(apiKey, startDate, endDate) {
    const url = OPENAI_BASE + '/v1/organization/costs'
        + '?start_time=' + toUnixSeconds_(startDate)
        + '&end_time=' + toUnixSeconds_(endDate)
        + '&bucket_width=1d';

    return fetchAllPages_(url,
        {'Authorization': 'Bearer ' + apiKey, 'Content-Type': 'application/json'},
        function(json) {
            const rows = [];
            for (const bucket of json.data || []) {
                const date = new Date((bucket.start_time || 0) * 1000).toISOString().slice(0, 10);
                for (const result of bucket.results || []) {
                    rows.push(makeRow_({
                        date: date, source: 'openai', record_type: 'cost',
                        cost_eur: toCostCurrency_(result.amount?.value || 0, result.amount?.currency, date),
                        cost_type: result.line_item || '',
                    }));
                }
            }
            return rows;
        },
        function(json) { return json.has_more && json.next_page ? url + '&page=' + encodeURIComponent(json.next_page) : null; }
    );
}


// --- Section G2: ChatGPT workspace source ---

/** Fetch the daily ChatGPT workspace usage (ChatGPT, Codex and Work), one row per (day, user).
 *
 * Uses the Daily Usage Analytics API of the ChatGPT Admin API. Its totals carry the consumed credits (credit based
 * plans) or the billed cost_usd (USD billed plans), plus estimated_cost_usd (list price value of the credits).
 * cost_eur is the billed cost_usd if present (cost_type usd), otherwise estimated_cost_usd (cost_type credits).
 * The remaining totals and the per client breakdown are kept in the metadata column. Days without any activity
 * are skipped.
 *
 * Reference: https://chatgpt.com/public/admin/api-reference (Daily Usage), see also
 * https://learn.chatgpt.com/docs/enterprise/analytics-api
 */
function fetchChatgptUsage_(apiKey, workspaceId, startDate, endDate) {
    const url = CHATGPT_BASE + '/v1/analytics/workspaces/' + encodeURIComponent(workspaceId) + '/usage'
        + '?start_time=' + toUnixSeconds_(startDate)
        + '&end_time=' + toUnixSeconds_(endDate)
        + '&limit=1000';

    return fetchAllPages_(url,
        {'Authorization': 'Bearer ' + apiKey, 'Content-Type': 'application/json'},
        function(json) {
            const rows = [];
            for (const result of json.data || []) {
                const totals = result.totals || {};
                const costUsd = totals.cost_usd != null ? parseFloat(totals.cost_usd) || 0 : null;
                const estimatedUsd = parseFloat(totals.estimated_cost_usd) || 0;
                if (!Object.keys(totals).some(function(k) { return +totals[k]; })) {
                    continue;  // no activity
                }
                const date = new Date((result.start_time || 0) * 1000).toISOString().slice(0, 10);
                const meta = {...totals};
                delete meta.cost_usd;
                delete meta.estimated_cost_usd;
                if (result.clients && result.clients.length) {
                    meta.clients = result.clients;
                }
                rows.push(makeRow_({
                    date: date, source: 'chatgpt', record_type: 'usage',
                    actor: result.actor?.email || result.email || result.actor?.user_id || result.user_id || '',
                    input_tokens: +totals.input_tokens || 0,
                    output_tokens: +totals.output_tokens || 0,
                    cache_read_tokens: +(totals.cached_input_tokens || totals.input_cached_tokens) || 0,
                    num_requests: +totals.messages || 0,
                    cost_eur: toCostCurrency_(costUsd !== null ? costUsd : estimatedUsd, 'USD', date),
                    cost_type: costUsd !== null ? 'usd' : 'credits',
                    metadata: JSON.stringify(meta),
                }));
            }
            return rows;
        },
        function(json) { return json.has_more && json.next_page ? url + '&page=' + encodeURIComponent(json.next_page) : null; }
    );
}


// --- Section H: Sheet operations ---

/** Write fetched rows to the target sheet.
 *
 * Removes any existing rows whose (date, source) key is in fetchedKeys, then appends all new rows.
 */
function appendToSheet_(spreadsheet, newRows, fetchedKeys) {
    const sheet = SheetUtil.ensureSheet(spreadsheet, 'Data-' + new Date().getUTCFullYear());

    let lastRow = sheet.getLastRow();

    // Ensure header row exists
    if (lastRow === 0) {
        sheet.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS]);
        lastRow = 1;
    }

    // Remove existing rows matching fetched (date, source) keys (contiguous ranges, bottom-to-top)
    if (lastRow > 1 && fetchedKeys.size > 0) {
        const tz = spreadsheet.getSpreadsheetTimeZone();
        const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
        let i = data.length - 1;
        while (i >= 0) {
            const val = data[i][0];
            const dateStr = val instanceof Date
                ? Utilities.formatDate(val, tz, 'yyyy-MM-dd') : String(val);
            const key = dateStr + '|' + String(data[i][1]);
            if (fetchedKeys.has(key)) {
                const rangeEnd = i;
                while (i > 0) {
                    const prev = data[i - 1][0];
                    const prevStr = prev instanceof Date
                        ? Utilities.formatDate(prev, tz, 'yyyy-MM-dd') : String(prev);
                    const prevKey = prevStr + '|' + String(data[i - 1][1]);
                    if (!fetchedKeys.has(prevKey)) break;
                    i--;
                }
                sheet.deleteRows(i + 2, rangeEnd - i + 1);
            }
            i--;
        }
    }

    // Append new rows
    if (newRows.length > 0) {
        const rowArrays = newRows.map(function(obj) {
            return COLUMNS.map(function(col) { return obj[col] !== undefined ? obj[col] : ''; });
        });
        sheet.getRange(sheet.getLastRow() + 1, 1, rowArrays.length, COLUMNS.length).setValues(rowArrays);
    }

    Logger.log('Sheet updated: %s data rows', sheet.getLastRow() - 1);
}


// --- Section I: Static data (seat based costs) ---

/** Keep the seat cost rows of the current (UTC) month in Static-Data-<year> up to date.
 *
 * - For each provider of STATIC_CARRY_FORWARD_PROVIDERS without seat rows for the current month, they are created by
 *   copying its seat rows of the most recent earlier month (falling back to the previous year's sheet in January).
 *   Seat counts and EUR prices are carried forward unchanged; user_count gets a note asking for a manual update from
 *   the members export, because no API exposes the claude.ai Team seat tiers.
 * - The eur-to-usd column of the current month's rows is set to the latest EUR->USD reference rate (4 decimals).
 *   It is informational only (seat prices are EUR) and refreshed on every run until the month is over.
 *   Cells carrying a note that does not start with STATIC_AUTO_NOTE_PREFIX are treated as manual and left alone.
 *
 * Past months are never modified.
 *
 * @param {Spreadsheet} spreadsheet The spreadsheet holding the Static-Data-<year> sheets.
 */
function updateStaticData_(spreadsheet) {
    const now = new Date();
    const year = now.getUTCFullYear();
    const month = now.getUTCMonth() + 1;
    const today = now.toISOString().slice(0, 10);

    const sheet = SheetUtil.ensureSheet(spreadsheet, STATIC_SHEET_PREFIX + year);
    if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, STATIC_COLUMNS.length).setValues([STATIC_COLUMNS]);
    }
    const table = readStaticTable_(sheet);

    const rate = SheetUtil.round(Currency.convertCurrency('EUR', 'USD', 1), 4);
    const rateNote = STATIC_AUTO_NOTE_PREFIX + ' ECB reference rate EUR\u2192USD of ' + today
        + ', refreshed daily while the month is current. Informational only, seat prices are EUR.'
        + ' Replace the note to pin a manual value (e.g. the rate implied by the invoice).';

    const current = table.rows.filter(function(r) { return isCarriedForward_(r) && r.month === month; });
    let updated = 0;
    for (const r of current) {
        const cell = sheet.getRange(r.rowNumber, table.col.rate + 1);
        const note = cell.getNote() || '';
        if (note && note.indexOf(STATIC_AUTO_NOTE_PREFIX) !== 0) {
            continue; // manual value, leave alone
        }
        if (r.rate !== rate || note !== rateNote) {
            cell.setValue(rate).setNote(rateNote);
            updated++;
        }
    }
    if (current.length > 0) {
        Logger.log('Static data: %s/%s rows for %s-%s refreshed (EUR->USD %s)', updated, current.length, year, month, rate);
    }

    // Providers without rows for the current month yet: carry their most recent earlier month forward
    const previousSheet = spreadsheet.getSheetByName(STATIC_SHEET_PREFIX + (year - 1));
    let previousRows = null;
    for (const provider of Object.keys(STATIC_CARRY_FORWARD_PROVIDERS)) {
        if (current.some(function(r) { return r.provider === provider; })) {
            continue;
        }
        let template = latestMonthRows_(table.rows, month, provider);
        let templateSource = STATIC_SHEET_PREFIX + year;
        if (template.length === 0 && previousSheet && previousSheet.getLastRow() > 1) {
            previousRows = previousRows || readStaticTable_(previousSheet).rows;
            template = latestMonthRows_(previousRows, 13, provider);
            templateSource = STATIC_SHEET_PREFIX + (year - 1);
        }
        if (template.length === 0) {
            Logger.log('Static data: no earlier %s rows to carry forward into %s-%s, add them manually', provider, year, month);
            continue;
        }

        const countNote = STATIC_AUTO_NOTE_PREFIX + ' carried forward from ' + templateSource + ' month ' + template[0].month
            + ' on ' + today + '. Update from ' + STATIC_CARRY_FORWARD_PROVIDERS[provider] + ' and remove this note.';
        const width = table.header.length;
        const values = template.map(function(t) {
            const row = new Array(width).fill('');
            row[table.col.month] = month;
            row[table.col.provider] = t.provider;
            row[table.col.count] = t.count;
            row[table.col.type] = t.type;
            row[table.col.cost] = t.cost;
            row[table.col.rate] = rate;
            return row;
        });

        const firstRow = sheet.getLastRow() + 1;
        const range = sheet.getRange(firstRow, 1, values.length, width);
        range.setValues(values);
        sheet.getRange(firstRow, table.col.month + 1, values.length, 1).setNumberFormat('0');
        sheet.getRange(firstRow, table.col.count + 1, values.length, 1).setNumberFormat('0').setNote(countNote);
        sheet.getRange(firstRow, table.col.cost + 1, values.length, 1).setNumberFormat('#,##0.00"\u20ac"');
        sheet.getRange(firstRow, table.col.rate + 1, values.length, 1).setNumberFormat('0.0000').setNote(rateNote);

        Logger.log('Static data: added %s %s rows for %s-%s (carried forward from %s month %s, EUR->USD %s)',
            values.length, provider, year, month, templateSource, template[0].month, rate);
    }
}


/** Read a Static-Data sheet into {header, col, rows}. Columns are located by header name. */
function readStaticTable_(sheet) {
    const lastColumn = Math.max(sheet.getLastColumn(), STATIC_COLUMNS.length);
    const header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(SheetUtil.sanitizeColumnName);
    const indexOf = function(name) {
        const i = header.indexOf(SheetUtil.sanitizeColumnName(name));
        if (i < 0) throw new Error('Sheet ' + sheet.getName() + ' is missing column "' + name + '"');
        return i;
    };
    const col = {
        month: indexOf(STATIC_COLUMNS[0]),
        provider: indexOf(STATIC_COLUMNS[1]),
        count: indexOf(STATIC_COLUMNS[2]),
        type: indexOf(STATIC_COLUMNS[3]),
        cost: indexOf(STATIC_COLUMNS[4]),
        rate: indexOf(STATIC_COLUMNS[5]),
    };

    const lastRow = sheet.getLastRow();
    const data = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues() : [];
    const rows = [];
    data.forEach(function(r, i) {
        const m = +r[col.month];
        if (!(m >= 1 && m <= 12)) return;
        rows.push({
            rowNumber: i + 2,
            month: m,
            provider: String(r[col.provider] || '').trim(),
            count: r[col.count],
            type: r[col.type],
            cost: r[col.cost],
            rate: r[col.rate],
        });
    });

    return {header: header, col: col, rows: rows};
}


/** Whether a static data row is a seat row of STATIC_CARRY_FORWARD_PROVIDERS, carried forward into each new month. */
function isCarriedForward_(row) {
    const type = String(row.type || '').trim().toLowerCase();
    return Object.prototype.hasOwnProperty.call(STATIC_CARRY_FORWARD_PROVIDERS, row.provider)
        && !STATIC_INVOICE_TYPES.some(function(t) { return t.toLowerCase() === type; });
}


/** Seat rows of a provider for the latest month strictly before the given month (empty if none). */
function latestMonthRows_(rows, beforeMonth, provider) {
    const candidates = rows.filter(function(r) { return isCarriedForward_(r) && r.provider === provider && r.month < beforeMonth; });
    if (candidates.length === 0) return [];
    const latest = Math.max.apply(null, candidates.map(function(r) { return r.month; }));
    return candidates.filter(function(r) { return r.month === latest; });
}


// --- Section J: Claude Team and ChatGPT Business invoices ---

/** Parse the invoices of a subscription (see INVOICE_SOURCES) received in a mailbox and update the
 * Static-Data-<year> sheets.
 *
 * Anthropic bills the Team plan seats and every auto recharge of extra usage by invoice (several per day,
 * depending on usage), OpenAI the ChatGPT Business seats monthly plus every seat change (prorated).
 * Anthropic attaches the invoice PDF to its mails, OpenAI links the Stripe hosted invoice, whose PDF is downloaded
 * (see readInvoices_). The PDF is parsed (see parseInvoice_) and its line items are
 * appended to the Invoices-<year> sheet (shared by all providers). That sheet is the record of the invoices seen,
 * keyed by provider and invoice number (receipts and repeated mails of an invoice are skipped) and message ID (mails
 * already handled are not fetched again).
 *
 * The Static-Data-<year> rows of each month with new invoices are then recalculated from all invoice line items
 * of that month (see updateStaticDataFromInvoices_).
 *
 * @param {Spreadsheet} spreadsheet The spreadsheet holding the Invoices-<year> and Static-Data-<year> sheets.
 * @param {string} provider The subscription's key in INVOICE_SOURCES (its Static-Data provider).
 * @param {string} mailbox The mailbox to search (impersonated using the service account credentials).
 * @param {string} startDate First day of the mails to read (YYYY-MM-DD). Their invoices are recorded whatever their
 *                           date of issue (e.g. invoices forwarded weeks later).
 * @param {string} endDate Day after the last day of the mails to read (YYYY-MM-DD, exclusive).
 * @param {undefined|string} searchExpression Optional Gmail search expression (defaults to the source's one).
 */
function fetchInvoices_(spreadsheet, provider, mailbox, startDate, endDate, searchExpression) {
    const source = INVOICE_SOURCES[provider];
    const props = getScriptProperties_();
    const credentials = props.getProperty(SERVICE_ACCOUNT_CREDENTIALS_PROP);
    if (!credentials) {
        throw new Error('No service account credentials at script property ' + SERVICE_ACCOUNT_CREDENTIALS_PROP);
    }
    const gmail = GmailClientV1.withImpersonatingService(JSON.parse(credentials), mailbox);

    // one more day on each side (time zones), mails and invoices read twice are skipped below
    const query = (searchExpression || source.search)
        + ' after:' + (toUnixSeconds_(startDate) - 86400) + ' before:' + (toUnixSeconds_(endDate) + 86400);
    Logger.log('  Searching %s for: %s', mailbox, query);
    const messages = gmail.listUserMessages(mailbox, query, null, false);

    const ledger = openInvoiceLedger_(spreadsheet, provider);
    for (let year = +startDate.slice(0, 4) - 1; year <= +endDate.slice(0, 4); year++) {
        ledger.load(year);
    }

    let firstError = null;
    for (const messageRef of messages) {
        if (ledger.hasMessage(messageRef.id)) {
            continue;
        }
        try {
            for (const invoice of readInvoices_(gmail, mailbox, messageRef.id, source)) {
                ledger.add(invoice, messageRef.id);
            }
        } catch (e) {
            Logger.log('  Failed to read invoice mail %s: %s', messageRef.id, e.message);
            firstError = firstError || e;
        }
    }

    Logger.log('  %s invoices: %s mails, %s new line items', source.name, messages.length, ledger.newItemCount());
    ledger.save();

    if (firstError) {
        throw firstError;
    }
}


/** The invoice line items of the Invoices-<year> sheets (read when first needed), to record new invoices of a provider.
 *
 * Invoices are recorded once, keyed by provider and invoice number. save() appends the new line items to the sheets
 * and recalculates the Static-Data-<year> rows of each month with new invoices (see updateStaticDataFromInvoices_).
 *
 * @param {Spreadsheet} spreadsheet The spreadsheet holding the Invoices-<year> and Static-Data-<year> sheets.
 * @param {string} provider The subscription's key in INVOICE_SOURCES (its Static-Data provider).
 */
function openInvoiceLedger_(spreadsheet, provider) {
    const ledger = {};
    const knownMessages = new Set();
    const knownInvoices = new Set();
    const newItems = [];
    const load = function(year) {
        if (!ledger[year]) {
            ledger[year] = readInvoiceLedger_(spreadsheet, year);
            for (const item of ledger[year]) {
                knownMessages.add(item.message_id);
                knownInvoices.add(item.provider + '|' + item.invoice);
            }
        }
    };

    return {
        /** Read the line items of a year (if not done yet). */
        load: load,

        /** Whether invoices of a mail are recorded in the years loaded so far. */
        hasMessage: function(messageId) {
            return knownMessages.has(messageId);
        },

        /** Record an invoice (see parseInvoice_), unless it is recorded already.
         *
         * @param {Object} invoice The parsed invoice.
         * @param {string} messageId The ID of the mail the invoice came with (or another note of its origin).
         */
        add: function(invoice, messageId) {
            load(+invoice.date.slice(0, 4));  // issued long before the mail, e.g. forwarded much later
            const key = provider + '|' + invoice.number;
            if (knownInvoices.has(key)) {
                return;
            }
            knownInvoices.add(key);
            const ratio = invoice.currency === COST_CURRENCY ? 1 : toCostCurrency_(1, invoice.currency, invoice.date);
            for (const item of invoice.items) {
                newItems.push({
                    date: invoice.date,
                    invoice: invoice.number,
                    kind: item.kind,
                    tier: item.tier,
                    description: item.description,
                    quantity: item.quantity,
                    unit_price: item.unitPrice,
                    amount: item.amount,
                    currency: invoice.currency,
                    amount_eur: SheetUtil.round(item.amount * ratio, 4),
                    message_id: messageId,
                    provider: provider,
                });
            }
            Logger.log('  Invoice %s of %s: %s %s (%s line items)', invoice.number, invoice.date,
                invoice.total, invoice.currency, invoice.items.length);
        },

        newItemCount: function() {
            return newItems.length;
        },

        /** Append the new line items to the sheets and recalculate the static data of the months concerned. */
        save: function() {
            const items = newItems.splice(0, newItems.length);
            const months = new Set();
            items.sort(function(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
            for (const item of items) {
                const year = +item.date.slice(0, 4);
                (ledger[year] = ledger[year] || []).push(item);
                months.add(item.date.slice(0, 7));
            }
            for (const year of new Set(items.map(function(item) { return +item.date.slice(0, 4); }))) {
                appendInvoiceLedger_(spreadsheet, year, items.filter(function(item) { return +item.date.slice(0, 4) === year; }));
            }
            for (const yearMonth of Array.from(months).sort()) {
                const year = +yearMonth.slice(0, 4);
                updateStaticDataFromInvoices_(spreadsheet, provider, year, +yearMonth.slice(5, 7), ledger[year]);
            }
        },
    };
}


/** Read and parse all invoices of a source in a mail (receipts and other PDFs are ignored).
 *
 * These are the invoice PDFs attached to the mail or, if there are none, the PDFs of the Stripe hosted invoice pages
 * linked in its body (OpenAI mails no invoice PDFs, see CHATGPT_INVOICE_SEARCH).
 */
function readInvoices_(gmail, mailbox, messageId, source) {
    const message = gmail.getUserMessage(mailbox, messageId, 'full');
    const bytesOf = function(body) {
        return body.attachmentId
            ? gmail.getUserMessageAttachmentBytes(mailbox, messageId, body.attachmentId)
            : Utilities.base64DecodeWebSafe(body.data + '='.repeat((4 - (body.data.length % 4)) % 4));
    };
    const invoices = [];
    const texts = [];
    const visit = function(part) {
        if (!part) return;
        const body = part.body || {};
        const isPdf = /\.pdf$/i.test(part.filename || '') || part.mimeType === 'application/pdf';
        if ((body.attachmentId || body.data) && isPdf) {
            const invoice = parseInvoice_(PdfText.extractLines(bytesOf(body)), source);
            if (invoice) {
                invoices.push(invoice);
            }
        } else if ((body.attachmentId || body.data) && /^text\/(plain|html)$/i.test(part.mimeType || '') && !part.filename) {
            texts.push(Utilities.newBlob(bytesOf(body)).getDataAsString('UTF-8'));
        }
        (part.parts || []).forEach(visit);
    };
    visit(message.payload);

    if (!invoices.length) {
        for (const url of stripeInvoicePdfEndpoints_(texts.join('\n'))) {
            const invoice = parseInvoice_(PdfText.extractLines(fetchStripeInvoicePdf_(url)), source);
            if (invoice) {
                invoices.push(invoice);
            }
        }
    }
    return invoices;
}


/** Find the Stripe hosted invoice pages linked in a mail body (see STRIPE_INVOICE_LINK).
 *
 * @param {string} text The mail body (plain text and/or HTML).
 *
 * @return {Array<string>} The STRIPE_INVOICE_PDF_ENDPOINT URL of each invoice linked (each invoice only once).
 */
function stripeInvoicePdfEndpoints_(text) {
    const urls = {};
    for (const m of String(text || '').matchAll(STRIPE_INVOICE_LINK)) {
        if (!urls[m[1]]) {
            urls[m[1]] = STRIPE_INVOICE_PDF_ENDPOINT + m[1] + (m[2] || '').replace(/&amp;/g, '&');
        }
    }
    return Object.keys(urls).map(function(key) { return urls[key]; });
}


/** Name a Stripe invoice in messages by its STRIPE_INVOICE_PDF_ENDPOINT URL: the account and the start of the invoice
 *  token (the whole token grants access to the invoice). */
function stripeInvoiceLabel_(endpointUrl) {
    return endpointUrl.slice(STRIPE_INVOICE_PDF_ENDPOINT.length).replace(/^(acct_\w+\/\w{0,12}).*$/, '$1...');
}


/** Download the PDF of a Stripe hosted invoice.
 *
 * @param {string} endpointUrl The invoice's STRIPE_INVOICE_PDF_ENDPOINT URL (see stripeInvoicePdfEndpoints_).
 *
 * @return {Array<number>} The PDF's bytes.
 */
function fetchStripeInvoicePdf_(endpointUrl) {
    const label = stripeInvoiceLabel_(endpointUrl);
    const fetchOk = function(url, what) {
        const response = UrlFetchApp.fetch(url, {muteHttpExceptions: true, followRedirects: true});
        if (response.getResponseCode() !== 200) {
            throw new Error('HTTP ' + response.getResponseCode() + ' fetching the ' + what + ' of Stripe invoice ' + label);
        }
        return response;
    };
    const fileUrl = (JSON.parse(fetchOk(endpointUrl, 'PDF link').getContentText()) || {}).file_url;
    if (!/^https:\/\//.test(fileUrl || '')) {
        throw new Error('No PDF link for Stripe invoice ' + label);
    }
    return fetchOk(fileUrl, 'PDF').getBlob().getBytes();
}


/** Parse the text lines of a Stripe generated invoice PDF (Anthropic and OpenAI use the same layout).
 *
 * Expected layout (cells of the lines as returned by PdfText.extractLines):
 *
 *   Invoice
 *   Invoice number | ABCD1234-0001
 *   Date of issue  | September 30, 2026
 *   ...
 *   Description                          | Qty | Unit price   | Tax | Amount
 *   Auto recharge extra usage, Team plan | 1   | €450.8172472 | 0%  | €450.82
 *   (optional detail lines, like the service period)
 *   Subtotal | €450.82
 *   (optional "Total excluding tax" and VAT lines)
 *   Total    | €450.82
 *
 * Line item amounts are before tax: the ChatGPT invoices charge German VAT, which is deductible input tax.
 *
 * @param {Array<{cells: Array<string>}|Array<string>>} lines The text lines (or their cells) of the PDF.
 * @param {Object} source The issuer's entry of INVOICE_SOURCES.
 *
 * @return {null|Object} The invoice {number, date, currency, total, items: [{description, kind, tier, quantity,
 *         unitPrice, amount}]}, or null if the document is no invoice of that issuer (for example a receipt).
 */
function parseInvoice_(lines, source) {
    const rows = lines.map(function(line) { return Array.isArray(line) ? line : line.cells; });
    const isTitle = function(title) {
        return rows.some(function(cells) { return cells.length === 1 && cells[0] === title; });
    };
    if (!isTitle('Invoice') || isTitle('Receipt')
        || !rows.some(function(cells) { return cells.some(function(c) { return source.issuer.test(c); }); })) {
        return null;
    }

    // older invoices place some values so close to their label that both end up in a single cell
    const valueOf = function(label) {
        const row = rows.find(function(cells) { return cells[0] === label && cells.length > 1; });
        if (row) {
            return row[row.length - 1];
        }
        const merged = rows.find(function(cells) { return cells.length === 1 && cells[0].startsWith(label + ' '); });
        return merged ? merged[0].slice(label.length + 1) : null;
    };

    // Stripe invoice numbers are PREFIX-NNNN, the PDF's fonts lack a character mapping for the hyphen
    const number = (valueOf('Invoice number') || '').replace(/\uFFFD/g, '-');
    const date = parseInvoiceDate_(valueOf('Date of issue') || '');
    const total = parseMoney_(valueOf('Total') || '');
    if (!number || !date || !total) {
        throw new Error('Invoice without number, date of issue or total: ' + JSON.stringify(rows));
    }

    const header = rows.findIndex(function(cells) {
        return cells[0] === 'Description' && cells[cells.length - 1] === 'Amount';
    });
    if (header < 0) {
        throw new Error('Invoice ' + number + ' without line item table: ' + JSON.stringify(rows));
    }

    // credits (e.g. "Unused time on ...") end with a lone minus sign, their amount wraps into the following line:
    //   Unused time on 4 × Team plan - Premium after 28 Jan 2026 | 4 | -
    //   Jan 28 – Feb 27, 2026                                     | €504.93
    const body = rows.slice(header + 1).map(function(cells) { return cells.slice(); });
    for (let i = 0; i + 1 < body.length; i++) {
        const next = body[i + 1];
        if (/^[-−–\uFFFD]$/.test(body[i][body[i].length - 1]) && next.length > 1 && parseMoney_(next[next.length - 1])) {
            body[i][body[i].length - 1] = '-' + next.pop();
        }
    }

    const items = [];
    for (const cells of body) {
        if (/^(Subtotal|Total|Amount due)/.test(cells[0])) {
            break;
        }
        if (cells.every(function(c) { return /^[\[\uFFFD]\d+[\]\uFFFD]$/.test(c); })) {
            continue;  // footnote marker (e.g. "[1]" above the tax rate)
        }

        let k = cells.length - 1;
        const amount = cells.length > 1 ? parseMoney_(cells[k]) : null;
        if (!amount) {
            // detail line of the previous item (e.g. the service period)
            if (items.length) {
                items[items.length - 1].details.push(cells.join(' '));
            }
            continue;
        }
        k--;
        if (k > 0 && /%/.test(cells[k])) k--;  // tax rate
        const unitPrice = k > 0 ? parseMoney_(cells[k]) : null;
        if (unitPrice) k--;
        const quantity = k > 0 && /^\d+$/.test(cells[k]) ? +cells[k--] : 1;
        const description = cells.slice(0, k + 1).join(' ');
        const kind = source.classify(description);
        items.push({
            description: description,
            details: [],
            kind: kind.kind,
            tier: kind.tier,
            quantity: quantity,
            unitPrice: unitPrice ? unitPrice.amount : amount.amount / quantity,
            amount: amount.amount,
        });
    }

    // the items must add up to the subtotal (before tax), otherwise the layout wasn't understood
    const subtotal = parseMoney_(valueOf('Subtotal') || '') || total;
    const sum = items.reduce(function(acc, item) { return acc + item.amount; }, 0);
    if (!items.length || Math.abs(sum - subtotal.amount) > 0.005 + 0.005 * items.length) {
        throw new Error('Invoice ' + number + ': line items sum up to ' + sum + ' instead of the subtotal '
            + subtotal.amount + ': ' + JSON.stringify(rows.slice(header)));
    }

    items.forEach(function(item) {
        if (item.details.length) {
            item.description += ' (' + item.details.join(', ') + ')';
        }
        delete item.details;
    });

    return {number: number, date: date, currency: total.currency, total: total.amount, items: items};
}


/** Classify a Claude Team invoice line item by its description.
 *
 * @return {{kind: string, tier: string}} kind is one of 'extra_usage', 'seat_adjustment' (prorated seat changes),
 *         'seats' (with tier 'Standard' or 'Premium') or 'other'.
 */
function classifyClaudeInvoiceItem_(description) {
    const tier = /\bpremium\b/i.test(description) ? 'Premium' : /\bstandard\b/i.test(description) ? 'Standard' : '';
    if (/extra usage/i.test(description)) {
        return {kind: 'extra_usage', tier: ''};
    }
    if (/remaining time|unused time|prorat/i.test(description)) {
        return {kind: 'seat_adjustment', tier: tier};
    }
    if (tier && /seat|team/i.test(description)) {
        return {kind: 'seats', tier: tier};
    }
    return {kind: 'other', tier: tier};
}


/** Classify a ChatGPT Business invoice line item by its description, like classifyClaudeInvoiceItem_.
 *
 * Seats are "ChatGPT Business Subscription (per seat)" (tier Standard) and "ChatGPT Business Premium
 * Subscription (per seat)" (tier Premium), seat changes "Remaining time on ..." and "Unused time on ...".
 * Purchased credits count as extra usage.
 */
function classifyChatgptInvoiceItem_(description) {
    const tier = /\bpremium\b/i.test(description) ? 'Premium' : 'Standard';
    if (/remaining time|unused time|prorat/i.test(description)) {
        return {kind: 'seat_adjustment', tier: tier};
    }
    if (/\bcredits?\b/i.test(description)) {
        return {kind: 'extra_usage', tier: ''};
    }
    if (/subscription|seat/i.test(description)) {
        return {kind: 'seats', tier: tier};
    }
    return {kind: 'other', tier: ''};
}


/** Parse an invoice date like "September 30, 2026" (or "30 September 2026") into YYYY-MM-DD (null if invalid). */
function parseInvoiceDate_(value) {
    const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    const text = String(value || '').trim();
    let m = /^([A-Za-z]+)\.? (\d{1,2}), (\d{4})$/.exec(text);
    let month, day, year;
    if (m) {
        month = months.indexOf(m[1].slice(0, 3).toLowerCase());
        day = +m[2];
        year = +m[3];
    } else if ((m = /^(\d{1,2}) ([A-Za-z]+)\.? (\d{4})$/.exec(text)) !== null) {
        month = months.indexOf(m[2].slice(0, 3).toLowerCase());
        day = +m[1];
        year = +m[3];
    } else {
        return null;
    }
    const d = new Date(Date.UTC(year, month, day));
    return month >= 0 && d.getUTCDate() === day ? d.toISOString().slice(0, 10) : null;
}


/** Parse an amount like "€450.82", "-€1,234.5" or "$12.00" into {amount, currency} (null if no amount). */
function parseMoney_(value) {
    const symbols = {'€': 'EUR', '$': 'USD', '£': 'GBP'};
    // U+FFFD: some invoice PDFs' fonts lack a character mapping for the minus sign
    const m = /^([-−–\uFFFD]?)\s*([€$£])\s*([-−–\uFFFD]?)\s*(\d[\d,]*(?:\.\d+)?)$/.exec(String(value || '').trim());
    if (!m) {
        return null;
    }
    const sign = m[1] || m[3] ? -1 : 1;
    return {amount: sign * parseFloat(m[4].replace(/,/g, '')), currency: symbols[m[2]]};
}


/** Read the line items of the Invoices-<year> sheet (empty if the sheet doesn't exist). */
function readInvoiceLedger_(spreadsheet, year) {
    const sheet = spreadsheet.getSheetByName(INVOICE_SHEET_PREFIX + year);
    if (!sheet || sheet.getLastRow() < 2) {
        return [];
    }
    const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
    const header = values[0].map(function(h) { return String(h).trim(); });
    const tz = spreadsheet.getSpreadsheetTimeZone();
    return values.slice(1).map(function(r) {
        const item = {};
        header.forEach(function(h, i) { item[h] = r[i]; });
        item.date = item.date instanceof Date ? Utilities.formatDate(item.date, tz, 'yyyy-MM-dd') : String(item.date);
        item.invoice = String(item.invoice);
        item.message_id = String(item.message_id);
        item.provider = String(item.provider || '') || INVOICE_LEGACY_PROVIDER;
        return item;
    });
}


/** Append line items to the Invoices-<year> sheet (created with a header if missing). */
function appendInvoiceLedger_(spreadsheet, year, items) {
    if (!items.length) return;
    const sheet = SheetUtil.ensureSheet(spreadsheet, INVOICE_SHEET_PREFIX + year);
    if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, INVOICE_COLUMNS.length).setValues([INVOICE_COLUMNS]);
    }
    let header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    // sheets created before a column was added (e.g. provider) get it appended to their header
    const missing = INVOICE_COLUMNS.filter(function(name) { return header.indexOf(name) < 0; });
    if (missing.length) {
        sheet.getRange(1, header.length + 1, 1, missing.length).setValues([missing]);
        header = header.concat(missing);
    }
    const values = items.map(function(item) {
        return header.map(function(h) { return item[h] !== undefined ? item[h] : ''; });
    });
    const firstRow = sheet.getLastRow() + 1;
    // keep dates (YYYY-MM-DD) and invoice numbers as text
    for (const name of ['date', 'invoice']) {
        if (header.indexOf(name) >= 0) {
            sheet.getRange(firstRow, header.indexOf(name) + 1, values.length, 1).setNumberFormat('@');
        }
    }
    sheet.getRange(firstRow, 1, values.length, header.length).setValues(values);
}


/** Calculate the static data rows of one month from its invoice line items.
 *
 * @param {Array<Object>} items Invoice line items (of any month, as in the Invoices-<year> sheet).
 * @param {number} month The month (1-12) to calculate.
 *
 * @return {Array<{type: string, count: number, cost: number, note: string}>} The rows: one per seat tier
 *         (quantity and EUR unit price of the latest invoice of the month billing that tier), plus the sums of
 *         extra usage and of seat adjustments (prorated charges and credits) as user_count 1 rows.
 */
function staticRowsFromInvoices_(items, month) {
    const monthItems = items.filter(function(item) { return +String(item.date).slice(5, 7) === month; });
    const rows = [];

    const latestByTier = {};
    for (const item of monthItems) {
        if (item.kind === 'seats' && item.tier && (!latestByTier[item.tier] || latestByTier[item.tier].date <= item.date)) {
            latestByTier[item.tier] = item;
        }
    }
    for (const tier of Object.keys(latestByTier).sort()) {
        const item = latestByTier[tier];
        const quantity = +item.quantity || 0;
        rows.push({
            type: tier,
            count: quantity,
            cost: quantity ? SheetUtil.round(+item.amount_eur / quantity, 2) : 0,
            note: STATIC_AUTO_NOTE_PREFIX + ' from invoice ' + item.invoice + ' of ' + item.date + '.',
        });
    }

    const sums = [['extra_usage', STATIC_EXTRA_USAGE_TYPE], ['seat_adjustment', STATIC_SEAT_ADJUSTMENT_TYPE]];
    for (const [kind, type] of sums) {
        const matching = monthItems.filter(function(item) { return item.kind === kind; });
        if (!matching.length) continue;
        const invoices = Array.from(new Set(matching.map(function(item) { return item.invoice; })));
        const last = matching[matching.length - 1];
        rows.push({
            type: type,
            count: 1,
            cost: SheetUtil.round(matching.reduce(function(acc, item) { return acc + (+item.amount_eur || 0); }, 0), 2),
            note: STATIC_AUTO_NOTE_PREFIX + ' sum of ' + invoices.length + ' invoice(s), the last one ' + last.invoice
                + ' of ' + last.date + '.',
        });
    }
    return rows;
}


/** Write the static data rows of a provider calculated from its invoices into Static-Data-<year>.
 *
 * Existing rows of the month (matched by provider and type) are updated, missing ones are appended.
 * Rows whose user_count or cost cell carries a note not starting with STATIC_AUTO_NOTE_PREFIX are manual and left alone.
 */
function updateStaticDataFromInvoices_(spreadsheet, provider, year, month, items) {
    const computed = staticRowsFromInvoices_(items.filter(function(item) { return item.provider === provider; }), month);
    if (!computed.length) return;

    const sheet = SheetUtil.ensureSheet(spreadsheet, STATIC_SHEET_PREFIX + year);
    if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, STATIC_COLUMNS.length).setValues([STATIC_COLUMNS]);
    }
    const table = readStaticTable_(sheet);
    const monthRows = table.rows.filter(function(r) { return r.provider === provider && r.month === month; });
    let rate = null;

    for (const c of computed) {
        const existing = monthRows.find(function(r) { return String(r.type).trim().toLowerCase() === c.type.toLowerCase(); });
        if (existing) {
            const countCell = sheet.getRange(existing.rowNumber, table.col.count + 1);
            const costCell = sheet.getRange(existing.rowNumber, table.col.cost + 1);
            const isManual = [countCell.getNote(), costCell.getNote()].some(function(note) {
                return note && note.indexOf(STATIC_AUTO_NOTE_PREFIX) !== 0;
            });
            if (isManual) {
                Logger.log('  Static data %s-%s %s: manual values kept (invoices: %s x %s)', year, month, c.type, c.count, c.cost);
                continue;
            }
            if (+existing.count !== c.count || SheetUtil.round(+existing.cost, 2) !== c.cost || countCell.getNote() !== c.note) {
                countCell.setValue(c.count).setNote(c.note);
                costCell.setValue(c.cost).setNote(c.note);
                Logger.log('  Static data %s-%s %s: %s x %s', year, month, c.type, c.count, c.cost);
            }
        } else {
            if (rate === null) {
                rate = monthRows.length ? monthRows[0].rate : SheetUtil.round(Currency.convertCurrency('EUR', 'USD', 1), 4);
            }
            const row = new Array(table.header.length).fill('');
            row[table.col.month] = month;
            row[table.col.provider] = provider;
            row[table.col.count] = c.count;
            row[table.col.type] = c.type;
            row[table.col.cost] = c.cost;
            row[table.col.rate] = rate;
            const rowNumber = sheet.getLastRow() + 1;
            sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
            sheet.getRange(rowNumber, table.col.month + 1).setNumberFormat('0');
            sheet.getRange(rowNumber, table.col.count + 1).setNumberFormat('0').setNote(c.note);
            sheet.getRange(rowNumber, table.col.cost + 1).setNumberFormat('#,##0.00"€"').setNote(c.note);
            sheet.getRange(rowNumber, table.col.rate + 1).setNumberFormat('0.0000');
            Logger.log('  Static data %s-%s %s: added %s x %s', year, month, c.type, c.count, c.cost);
        }
    }
}
