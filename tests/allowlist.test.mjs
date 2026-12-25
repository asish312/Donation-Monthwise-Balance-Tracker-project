import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { test } from 'node:test';

const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..');
const codeSrc = fs.readFileSync(path.join(root, 'src/Code.gs'), 'utf8');

function harness(props = {}, activeEmail = '') {
  let sheetOpened = false;
  let rendered = false;
  const ctx = vm.createContext({
    console: { log() {}, warn() {}, error() {} },
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    PropertiesService: {
      getScriptProperties: () => ({
        getProperties: () => Object.assign({}, props)
      })
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => activeEmail }),
      getScriptTimeZone: () => 'Asia/Kolkata'
    },
    Utilities: {
      formatDate: () => '2026-12-25 20:00:00'
    },
    SpreadsheetApp: {
      openById: () => {
        sheetOpened = true;
        throw new Error('unexpected sheet open');
      }
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    HtmlService: {
      createHtmlOutputFromFile: () => {
        rendered = true;
        return {
          setTitle() { return this; },
          addMetaTag() { return this; }
        };
      },
      createHtmlOutput: (html) => ({
        html,
        setTitle() { return this; },
        addMetaTag() { return this; }
      })
    }
  });
  vm.runInContext(codeSrc, ctx, { filename: 'src/Code.gs' });
  return { ctx, stats: () => ({ sheetOpened, rendered }) };
}

test('blank ALLOWED_USERS keeps open deployment behavior', () => {
  const h = harness({ ALLOWED_USERS: '' }, '');
  h.ctx.doGet();
  assert.equal(h.stats().rendered, true);
});

test('ALLOWED_USERS permits listed emails case-insensitively and blocks others', () => {
  const props = { ALLOWED_USERS: 'asish312@gmail.com, SusilPanda4321@gmail.com' };
  for (const ok of ['asish312@gmail.com', 'SUSILPANDA4321@gmail.com']) {
    const h = harness(props, ok);
    h.ctx.doGet();
    assert.equal(h.stats().rendered, true);
  }

  const denied = harness(props, 'other@example.com');
  const page = denied.ctx.doGet();
  assert.equal(denied.stats().rendered, false);
  assert.match(page.html, /BT-AUTH-03/);
  assert.match(page.html, /Open Public Demo/);
  assert.match(page.html, /target="_top"/);
  assert.match(page.html, /https:\/\/asish312\.github\.io\/Donation-Monthwise-Balance-Tracker-project\//);
  assert.doesNotMatch(page.html, /other@example\.com/);

  const blank = harness(props, '');
  const blankPage = blank.ctx.doGet();
  assert.equal(blank.stats().rendered, false);
  assert.match(blankPage.html, /BT-AUTH-02/);
});

test('invalid ALLOWED_USERS fails closed with BT-AUTH-01', () => {
  for (const bad of ['not-an-email', '*@gmail.com', ',,,']) {
    const h = harness({ ALLOWED_USERS: bad }, 'asish312@gmail.com');
    const page = h.ctx.doGet();
    assert.equal(h.stats().rendered, false);
    assert.match(page.html, /BT-AUTH-01/);
  }
});

test('UNAUTH_REDIRECT_URL accepts only https and falls back to default demo URL', () => {
  const custom = harness(
    { ALLOWED_USERS: 'asish312@gmail.com', UNAUTH_REDIRECT_URL: 'https://example.org/demo' },
    'stranger@example.org'
  );
  assert.match(custom.ctx.doGet().html, /https:\/\/example\.org\/demo/);

  const bad = harness(
    { ALLOWED_USERS: 'asish312@gmail.com', UNAUTH_REDIRECT_URL: 'javascript:alert(1)' },
    'stranger@example.org'
  );
  assert.match(bad.ctx.doGet().html, /https:\/\/asish312\.github\.io\/Donation-Monthwise-Balance-Tracker-project\//);
  assert.doesNotMatch(bad.ctx.doGet().html, /javascript:/i);
});

test('RPCs deny unlisted users before touching the spreadsheet', () => {
  const h = harness({ ALLOWED_USERS: 'asish312@gmail.com' }, 'stranger@example.com');
  assert.throws(() => h.ctx.getAppData(), /authorized members/);
  assert.throws(() => h.ctx.exportDonationViewPdf('ALL', 'ALL'), /authorized members/);
  assert.throws(() => h.ctx.addDonation({}), /authorized members/);
  assert.throws(() => h.ctx.updateDonation({ rowNumber: 2 }), /authorized members/);
  assert.throws(() => h.ctx.deleteDonation(2, 1), /authorized members/);
  assert.equal(h.stats().sheetOpened, false);
});
