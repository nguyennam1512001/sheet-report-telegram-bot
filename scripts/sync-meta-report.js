const axios = require('axios');
const { google } = require('googleapis');

const META_API_VERSION = 'v27.0';
const TIME_ZONE = 'Asia/Ho_Chi_Minh';
const SHEET_ID = process.env.META_SPREADSHEET_ID;
const SHEET_NAME = process.env.META_SHEET_NAME || 'Data gốc tải về';
const GOOGLE_SERVICE_ACCOUNT_JSON = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
const META_ACCESS_TOKEN = process.env.META_ACCESS_TOKEN;
const META_AD_ACCOUNT_IDS = process.env.META_AD_ACCOUNT_IDS;
const REPORT_DATE = process.env.REPORT_DATE;

function required(value, name) {
  if (!value || !String(value).trim()) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
  return String(value).trim();
}

function parseAccountIds(value) {
  const ids = required(value, 'META_AD_ACCOUNT_IDS')
    .split(/[\s,;]+/)
    .map((id) => id.trim().replace(/^act_/i, ''))
    .filter(Boolean);

  if (ids.some((id) => !/^\d+$/.test(id))) {
    throw new Error('META_AD_ACCOUNT_IDS must contain numeric ad account IDs separated by commas or newlines.');
  }

  const uniqueIds = [...new Set(ids)];
  if (uniqueIds.length === 0) {
    throw new Error('META_AD_ACCOUNT_IDS did not contain any ad account IDs.');
  }
  return uniqueIds;
}

function getYesterdayInVietnam() {
  const nowParts = new Intl.DateTimeFormat('en-CA', {
    timeZone: TIME_ZONE,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).formatToParts(new Date());
  const parts = Object.fromEntries(nowParts.map(({ type, value }) => [type, value]));
  const yesterday = new Date(Date.UTC(Number(parts.year), Number(parts.month) - 1, Number(parts.day) - 1));
  return yesterday.toISOString().slice(0, 10);
}

function getReportDate() {
  const requested = String(REPORT_DATE || '').trim();
  if (!requested) return getYesterdayInVietnam();

  if (!/^\\d{4}-\\d{2}-\\d{2}$/.test(requested)) {
    throw new Error('REPORT_DATE must use YYYY-MM-DD format.');
  }
  const parsed = new Date(requested + 'T00:00:00.000Z');
  if (Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== requested) {
    throw new Error('REPORT_DATE must be a valid calendar date.');
  }
  return requested;
}
function quoteSheetName(name) {
  return `'${name.replace(/'/g, "''")}'`;
}

async function graphGet(path, params = {}) {
  try {
    const response = await axios.get(`https://graph.facebook.com/${META_API_VERSION}/${path}`, {
      params,
      headers: { Authorization: `Bearer ${META_ACCESS_TOKEN}` },
      timeout: 60000,
    });
    return response.data;
  } catch (error) {
    const status = error.response?.status;
    const message = error.response?.data?.error?.message || error.message;
    throw new Error(`Meta API request failed${status ? ` (HTTP ${status})` : ''}: ${message}`);
  }
}

async function graphGetAll(path, params = {}) {
  const records = [];
  let after;
  const seenCursors = new Set();

  while (true) {
    const page = await graphGet(path, { ...params, ...(after ? { after } : {}) });
    records.push(...(page.data || []));

    const nextAfter = page.paging?.cursors?.after;
    if (!nextAfter || seenCursors.has(nextAfter)) break;
    seenCursors.add(nextAfter);
    after = nextAfter;
  }

  return records;
}

function sumAction(actions, actionType) {
  const matches = (actions || []).filter((action) => action.action_type === actionType);
  if (matches.length === 0) return null;

  const total = matches.reduce((sum, action) => sum + Number(action.value || 0), 0);
  return Number.isFinite(total) ? total : null;
}

async function fetchAccountRows(accountId, reportDate) {
  const accountPath = `act_${accountId}`;
  const insights = await graphGetAll(`${accountPath}/insights`, {
    level: 'campaign',
    time_range: JSON.stringify({ since: reportDate, until: reportDate }),
    fields: 'campaign_id,campaign_name,spend,actions',
    limit: 500,
  });

  const campaigns = await graphGetAll(`${accountPath}/campaigns`, {
    fields: 'id,effective_status',
    effective_status: JSON.stringify(['ACTIVE', 'PAUSED', 'DELETED', 'ARCHIVED', 'IN_PROCESS', 'WITH_ISSUES']),
    limit: 500,
  });
  const statusByCampaignId = new Map(
    campaigns.map((campaign) => [String(campaign.id), String(campaign.effective_status || '').toLowerCase()])
  );

  return insights.map((campaign) => {
    const spend = Number(campaign.spend || 0);
    if (!Number.isFinite(spend)) {
      throw new Error(`Meta returned an invalid spend value for campaign ${campaign.campaign_id || '(unknown)'}.`);
    }

    return {
      accountId,
      campaignId: String(campaign.campaign_id || ''),
      campaignName: String(campaign.campaign_name || ''),
      status: statusByCampaignId.get(String(campaign.campaign_id || '')) || '',
      spend,
      comments: sumAction(campaign.actions, 'comment'),
      messages: sumAction(campaign.actions, 'onsite_conversion.messaging_conversation_started_7d'),
    };
  });
}

function toCell(value) {
  if (value === null || value === undefined || value === '') return {};
  if (typeof value === 'number') return { userEnteredValue: { numberValue: value } };
  return { userEnteredValue: { stringValue: String(value) } };
}

async function writeSnapshot(rows) {
  const spreadsheetId = required(SHEET_ID, 'META_SPREADSHEET_ID');
  let serviceAccount;
  try {
    serviceAccount = JSON.parse(required(GOOGLE_SERVICE_ACCOUNT_JSON, 'GOOGLE_SERVICE_ACCOUNT_JSON'));
  } catch (error) {
    if (error.message.startsWith('Missing required')) throw error;
    throw new Error('GOOGLE_SERVICE_ACCOUNT_JSON is not valid JSON.');
  }

  if (!serviceAccount.client_email || !serviceAccount.private_key) {
    throw new Error('GOOGLE_SERVICE_ACCOUNT_JSON must include client_email and private_key.');
  }

  const auth = new google.auth.JWT(
    serviceAccount.client_email,
    null,
    serviceAccount.private_key,
    ['https://www.googleapis.com/auth/spreadsheets']
  );
  await auth.authorize();
  const sheets = google.sheets({ version: 'v4', auth });

  const metadata = await sheets.spreadsheets.get({ spreadsheetId });
  const targetSheet = (metadata.data.sheets || []).find(
    (sheet) => sheet.properties?.title === SHEET_NAME
  );
  if (!targetSheet) {
    throw new Error(`Google Sheets tab not found: ${SHEET_NAME}`);
  }

  const existing = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${quoteSheetName(SHEET_NAME)}!N3:T`,
  });
  const previousRowCount = (existing.data.values || []).length;
  const rowsToWrite = Math.max(previousRowCount, rows.length);
  if (rowsToWrite === 0) {
    console.log('No previous or new rows to update; the target range is already empty.');
    return;
  }

  const values = rows.map((row) => [
    row.accountId,
    row.campaignId,
    row.campaignName,
    row.status,
    row.spend,
    row.comments,
    row.messages,
  ]);
  while (values.length < rowsToWrite) values.push([null, null, null, null, null, null, null]);

  await sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: {
      requests: [{
        updateCells: {
          range: {
            sheetId: targetSheet.properties.sheetId,
            startRowIndex: 2,
            endRowIndex: 2 + rowsToWrite,
            startColumnIndex: 13,
            endColumnIndex: 20,
          },
          rows: values.map((row) => ({ values: row.map(toCell) })),
          fields: 'userEnteredValue',
        },
      }],
    },
  });

  console.log(`Replaced Data rows in ${SHEET_NAME}!N3:T with ${rows.length} campaign rows; cleared ${Math.max(0, previousRowCount - rows.length)} old trailing rows.`);
}

async function main() {
  required(META_ACCESS_TOKEN, 'META_ACCESS_TOKEN');
  const accountIds = parseAccountIds(META_AD_ACCOUNT_IDS);
  const reportDate = getReportDate();
  console.log(`Fetching campaign report for ${reportDate} (${TIME_ZONE}) across ${accountIds.length} ad accounts.`);

  const rows = [];
  for (const accountId of accountIds) {
    rows.push(...await fetchAccountRows(accountId, reportDate));
  }

  rows.sort((a, b) => b.spend - a.spend
    || a.accountId.localeCompare(b.accountId)
    || a.campaignId.localeCompare(b.campaignId));

  await writeSnapshot(rows);
  console.log(`Meta Ads snapshot completed for ${reportDate}.`);
}

main().catch((error) => {
  console.error('Meta Ads sync failed:', error.message || error);
  process.exitCode = 1;
});
