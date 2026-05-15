/**
 * Google Apps Script Newsletter Email Automation
 *
 * This script reads recipients from a Google Sheet, uses a Gmail draft as the
 * HTML email template, replaces placeholders, sends emails, and writes the
 * result back to the sheet.
 *
 * Expected recipient sheet columns:
 * A Company | B Name | C Email | D Status | E Sent At | F Error Message | G Email Status
 *
 * Supported Gmail draft placeholders:
 * {{name}}, {{Name}}, {{company}}, {{Company}}, {{whatsapp_cta}}, {{WhatsAppCTA}},
 * {phone}, {wa_text}, {cta_label}, {{CtaLabel}}
 */

const CFG = {
  MAX_EMAILS_PER_RUN: 100,
  HEADER_ROW: 1,
  COLS: {
    COMPANY: 1,
    NAME: 2,
    EMAIL: 3,
    STATUS: 4,
    SENT_AT: 5,
    ERROR: 6
  },
  STATUS: {
    SENT: 'Sent',
    FAILED: 'Failed'
  },
  CONTROL: {
    SHEET: 'control_panel',
    STARTED: 'B1',
    COMPLETED: 'B2',
    ABORTED: 'B3',
    TRIGGERED_BY: 'D1',
    INPUT_SHEET: 'B12',
    SENDER_NAME: 'C12',
    PHONE: 'D12',
    CTA_LABEL: 'B14',
    DRAFT_SUBJECT: 'C14',
    CTA_WHATSAPP_TEXT: 'B16',
    SUBJECT_LIST_RANGE: 'E12:E20'
  },
  DELAY_MS_MIN: 1000,
  DELAY_MS_MAX: 3000,
  TEST_DELAY_MS_MIN: 300,
  TEST_DELAY_MS_MAX: 800,
  RETRY_ATTEMPTS: 3
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Newsletter Email')
    .addItem('Test Run', 'testNewsletterEmail')
    .addItem('Send Live', 'sendNewsletterEmails')
    .addSeparator()
    .addItem('Check Email Validity', 'checkEmailValidity')
    .addItem('Check Email Quota', 'checkEmailQuota')
    .addToUi();
}

function testNewsletterEmail() {
  runNewsletterBlast({ mode: 'test', cap: 1 });
}

function sendNewsletterEmails() {
  runNewsletterBlast({ mode: 'live', cap: CFG.MAX_EMAILS_PER_RUN });
}

function runNewsletterBlast(options) {
  const mode = options.mode;
  const cap = options.cap;
  const lock = LockService.getScriptLock();
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const controlSheet = spreadsheet.getSheetByName(CFG.CONTROL.SHEET);
  const runId = Utilities.getUuid().slice(0, 8);
  const startedAt = new Date();
  const activeUser = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || 'Unknown user';

  try {
    lock.waitLock(30000);

    if (!controlSheet) {
      throw new Error(`Missing required sheet: ${CFG.CONTROL.SHEET}`);
    }

    setCellValue(controlSheet, CFG.CONTROL.STARTED, `Started ${startedAt.toLocaleString()} - Run ${runId}`);
    setCellValue(controlSheet, CFG.CONTROL.COMPLETED, '');
    setCellValue(controlSheet, CFG.CONTROL.ABORTED, '');
    setCellValue(controlSheet, CFG.CONTROL.TRIGGERED_BY, `Triggered by: ${activeUser}`);

    const control = readControlValues(controlSheet);
    const recipientSheet = spreadsheet.getSheetByName(control.inputSheetName);

    if (!recipientSheet) {
      throw new Error(`Sheet '${control.inputSheetName}' not found. Check control_panel!B12.`);
    }

    const lastRow = recipientSheet.getLastRow();
    if (lastRow <= CFG.HEADER_ROW) {
      throw new Error('No recipient rows found.');
    }

    const lastColumn = Math.max(recipientSheet.getLastColumn(), CFG.COLS.ERROR);
    const values = recipientSheet.getRange(1, 1, lastRow, lastColumn).getValues();
    const draftHtml = getGmailDraftHtml(control.draftSubject);
    const candidateRows = findUnsentRows(values);

    if (candidateRows.length === 0) {
      setCellValue(controlSheet, CFG.CONTROL.ABORTED, 'Info: No unsent rows found.');
      return;
    }

    const rowsToProcess = mode === 'test' ? candidateRows.slice(0, 1) : candidateRows.slice(0, cap);
    let sentCount = 0;
    let failedCount = 0;
    let subjectIndex = 0;

    rowsToProcess.forEach((rowNumber) => {
      const rowValues = values[rowNumber - 1];
      const company = safeString(rowValues[CFG.COLS.COMPANY - 1]) || 'your company';
      const name = safeString(rowValues[CFG.COLS.NAME - 1]) || 'there';
      const email = safeString(rowValues[CFG.COLS.EMAIL - 1]);
      const subject = pickSubject(control.subjectList, control.draftSubject, subjectIndex);

      try {
        if (!looksLikeEmail(email)) {
          throw new Error('Invalid email address');
        }

        const whatsappCta = buildWhatsappCta(control.phoneDigits, control.ctaLabel, control.whatsappText);
        const htmlBody = renderTemplate(draftHtml, {
          name,
          company,
          whatsappCta,
          phoneDigits: control.phoneDigits,
          whatsappText: control.whatsappText,
          ctaLabel: control.ctaLabel
        });

        if (mode === 'test') {
          const testHtml = buildTestBanner(email) + htmlBody;
          sendEmailWithRetry({
            to: activeUser,
            subject: `[TEST - ${runId}] ${subject}`,
            htmlBody: testHtml,
            senderName: control.senderName
          });
          sentCount++;
          subjectIndex++;
          Utilities.sleep(randomInt(CFG.TEST_DELAY_MS_MIN, CFG.TEST_DELAY_MS_MAX));
          return;
        }

        sendEmailWithRetry({
          to: email,
          subject,
          htmlBody,
          senderName: control.senderName
        });

        markSent(recipientSheet, rowNumber, runId);
        sentCount++;
        subjectIndex++;
        Utilities.sleep(randomInt(CFG.DELAY_MS_MIN, CFG.DELAY_MS_MAX));
      } catch (error) {
        failedCount++;

        if (mode === 'live') {
          markFailed(recipientSheet, rowNumber, error);
        }
      }
    });

    setCellValue(
      controlSheet,
      CFG.CONTROL.COMPLETED,
      `Completed ${mode.toUpperCase()} - ${sentCount} sent, ${failedCount} failed at ${new Date().toLocaleString()} - Run ${runId}`
    );
  } catch (error) {
    if (controlSheet) {
      setCellValue(controlSheet, CFG.CONTROL.ABORTED, `Aborted: ${error.message}`);
    }
    throw error;
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // Ignore lock release errors.
    }
  }
}

function readControlValues(controlSheet) {
  const readCell = (a1Notation) => safeString(controlSheet.getRange(a1Notation).getValue());
  const readList = (a1Notation) => controlSheet
    .getRange(a1Notation)
    .getValues()
    .flat()
    .map(safeString)
    .filter(Boolean);

  const inputSheetName = readCell(CFG.CONTROL.INPUT_SHEET);
  const senderName = readCell(CFG.CONTROL.SENDER_NAME);
  const phone = readCell(CFG.CONTROL.PHONE);
  const ctaLabel = readCell(CFG.CONTROL.CTA_LABEL) || 'Contact Us';
  const draftSubject = readCell(CFG.CONTROL.DRAFT_SUBJECT);
  const whatsappText = readCell(CFG.CONTROL.CTA_WHATSAPP_TEXT) || 'Hi, I would like to learn more.';
  const subjectList = readList(CFG.CONTROL.SUBJECT_LIST_RANGE);

  const missing = [];
  if (!inputSheetName) missing.push('control_panel!B12');
  if (!senderName) missing.push('control_panel!C12');
  if (!phone) missing.push('control_panel!D12');
  if (!draftSubject) missing.push('control_panel!C14');

  if (missing.length) {
    throw new Error(`Please fill required control values: ${missing.join(', ')}`);
  }

  const phoneDigits = phone.replace(/\D/g, '');
  if (!phoneDigits) {
    throw new Error('control_panel!D12 must contain a phone number.');
  }

  return {
    inputSheetName,
    senderName,
    phoneDigits,
    ctaLabel,
    draftSubject,
    whatsappText,
    subjectList
  };
}

function getGmailDraftHtml(draftSubject) {
  const threads = GmailApp.search(`in:drafts subject:"${draftSubject}"`, 0, 10);

  for (const thread of threads) {
    const messages = thread.getMessages();

    for (const message of messages) {
      if (message.isDraft() && message.getSubject() === draftSubject) {
        return message.getHtmlBody() || message.getBody() || '';
      }
    }
  }

  const draft = GmailApp.getDrafts().find((item) => {
    try {
      return item.getMessage().getSubject() === draftSubject;
    } catch (e) {
      return false;
    }
  });

  if (!draft) {
    throw new Error(`Gmail draft '${draftSubject}' was not found.`);
  }

  const message = draft.getMessage();
  return message.getHtmlBody() || message.getBody() || '';
}

function findUnsentRows(values) {
  const rows = [];

  for (let rowNumber = CFG.HEADER_ROW + 1; rowNumber <= values.length; rowNumber++) {
    const row = values[rowNumber - 1];
    const status = safeString(row[CFG.COLS.STATUS - 1]).toLowerCase();

    if (!status.startsWith(CFG.STATUS.SENT.toLowerCase())) {
      rows.push(rowNumber);
    }
  }

  return rows;
}

function renderTemplate(baseHtml, data) {
  const replacements = {
    name: htmlEscape(data.name),
    company: htmlEscape(data.company),
    whatsappCta: data.whatsappCta,
    phoneDigits: htmlEscape(data.phoneDigits),
    whatsappText: htmlEscape(encodeURIComponent(data.whatsappText || '')),
    ctaLabel: htmlEscape(data.ctaLabel)
  };

  return String(baseHtml || '')
    .replace(/{{\s*name\s*}}/gi, replacements.name)
    .replace(/{{\s*company\s*}}/gi, replacements.company)
    .replace(/{{\s*whatsapp_cta\s*}}/gi, replacements.whatsappCta)
    .replace(/{{\s*WhatsAppCTA\s*}}/g, replacements.whatsappCta)
    .replace(/{phone}/g, replacements.phoneDigits)
    .replace(/{wa_text}/g, replacements.whatsappText)
    .replace(/{cta_label}/g, replacements.ctaLabel)
    .replace(/{{\s*CtaLabel\s*}}/g, replacements.ctaLabel);
}

function sendEmailWithRetry(emailOptions) {
  let lastError;

  for (let attempt = 0; attempt < CFG.RETRY_ATTEMPTS; attempt++) {
    try {
      GmailApp.sendEmail(emailOptions.to, emailOptions.subject, '', {
        htmlBody: emailOptions.htmlBody,
        name: emailOptions.senderName
      });
      return;
    } catch (error) {
      lastError = error;
      const message = String(error && error.message || '');

      if (!/Service|Rate|Limit|Temporary|Internal/i.test(message)) {
        throw error;
      }

      backoffSleep(attempt);
    }
  }

  throw lastError || new Error('Unknown Gmail sending error');
}

function buildWhatsappCta(phoneDigits, label, message) {
  const url = `https://wa.me/${phoneDigits}?text=${encodeURIComponent(message)}`;
  return `
    <p>
      <a href="${htmlEscape(url)}"
         target="_blank"
         style="background-color:#25D366;color:#ffffff;padding:10px 18px;border-radius:5px;text-decoration:none;display:inline-block;font-weight:bold;">
        ${htmlEscape(label || 'Contact Us')}
      </a>
    </p>`;
}

function buildTestBanner(originalRecipient) {
  return `
    <div style="background:#fff3cd;color:#664d03;padding:8px 12px;border:1px solid #ffe69c;border-radius:6px;margin-bottom:12px;font-size:13px;">
      TEST EMAIL - Original recipient: ${htmlEscape(originalRecipient || 'N/A')}
    </div>`;
}

function pickSubject(subjectList, fallbackSubject, index) {
  if (!subjectList || subjectList.length === 0) {
    return fallbackSubject;
  }

  return subjectList[index % subjectList.length];
}

function markSent(sheet, rowNumber, runId) {
  sheet.getRange(rowNumber, CFG.COLS.STATUS).setValue(`${CFG.STATUS.SENT} - ${runId}`);
  sheet.getRange(rowNumber, CFG.COLS.SENT_AT).setValue(new Date());
  sheet.getRange(rowNumber, CFG.COLS.ERROR).setValue('');
}

function markFailed(sheet, rowNumber, error) {
  sheet.getRange(rowNumber, CFG.COLS.STATUS).setValue(CFG.STATUS.FAILED);
  sheet.getRange(rowNumber, CFG.COLS.ERROR).setValue(error && error.message ? error.message : String(error));
}

function backoffSleep(attempt) {
  const baseDelay = 500 * Math.pow(2, attempt);
  const jitter = Math.floor(Math.random() * 500);
  Utilities.sleep(Math.min(3000, baseDelay + jitter));
}

function looksLikeEmail(value) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value || '').trim());
}

function htmlEscape(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function safeString(value) {
  return value == null ? '' : String(value).trim();
}

function setCellValue(sheet, a1Notation, value) {
  sheet.getRange(a1Notation).setValue(value);
}

function randomInt(min, max) {
  const low = Math.ceil(min);
  const high = Math.floor(max);
  return Math.floor(Math.random() * (high - low + 1)) + low;
}
