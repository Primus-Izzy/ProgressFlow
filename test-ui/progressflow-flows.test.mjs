// Browser test of ProgressFlow's main flows with real data: setup from the sidebar, adding a student and an
// assignment, recording and correcting a mark, attendance, the overview, one student's progress, reports,
// the at-risk list, the guarded export and the Settings dialog (categories, grade scale, threshold).
// The generic ui.test.mjs only clicks through an empty spreadsheet.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const XSS_NAME = '<img src=x onerror="window.__xss=1">';

/** Open an rt.state.ui entry in Chromium with google.script.run wired to the mock runtime. */
async function openUi(browser, rt, ui, viewport) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept().catch(() => {}));
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      return JSON.stringify({ ok: false, error: e.message });
    }
  });
  await page.exposeBinding('__gasHost', async () => {});
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  return { page, errors };
}

test('set up, add a student and an assignment, record and correct a mark, attendance, reports, at-risk, export and Settings', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'Class', sheets: { Sheet1: [['Notes']] } }, timeZone: 'Pacific/Auckland', user: { email: 'teacher@school.example' } });
  rt.open('FULL');
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), { width: 300, height: 900 });
    const waitMessage = pattern => page.waitForFunction(source => new RegExp(source).test(document.getElementById('message-area').textContent), pattern.source);
    const tab = name => page.click(`.tab[data-tab="${name}"]`);

    // First run: the overview offers setup.
    await page.waitForSelector('#setup-card', { state: 'visible' });
    await page.click('#setup-button');
    await waitMessage(/ProgressFlow is ready/);
    assert.deepEqual(rt.sheetNames(), ['Sheet1', 'Students', 'Assignments', 'Grades', 'Attendance']);
    await page.waitForFunction(() => document.getElementById('setup-card').style.display === 'none');

    // Settings dialog: categories and scale (opened in its own window, as from the menu).
    rt.call('openSettings');
    const settings = await openUi(browser, rt, rt.lastUi(), { width: 480, height: 640 });
    await settings.page.waitForSelector('#category-rows input');
    await settings.page.fill('#category-name-0', 'Tests');
    await settings.page.fill('#category-weight-0', '60');
    await settings.page.click('text=Add category');
    await settings.page.fill('#category-name-1', 'Homework');
    await settings.page.fill('#category-weight-1', '40');
    await settings.page.click('#save-categories-btn');
    await settings.page.waitForFunction(() => /Grade categories saved/.test(document.getElementById('alert-area').textContent));
    assert.deepEqual(rt.callFromClient('getGradeCategories').categories.map(c => [c.name, c.weight]), [['Tests', 60], ['Homework', 40], ['Uncategorised', 0]]);
    await settings.page.fill('#atRiskThreshold', '75');
    await settings.page.fill('#className', 'Year 5');
    await settings.page.click('#save-btn');
    await settings.page.waitForSelector('.alert-success');
    assert.deepEqual(rt.callFromClient('getSettings'), { atRiskThreshold: 75, className: 'Year 5', schoolYear: '' });
    assert.deepEqual(settings.errors, []);

    // Students tab: add a student whose name tries to inject markup.
    await tab('students');
    await page.click('text=Add Student');
    await page.fill('#firstName', XSS_NAME);
    await page.fill('#lastName', 'Tester');
    await page.selectOption('#gradeLevel', '5');
    await page.fill('#enrollmentDate', '2026-02-02');
    await page.fill('#specialNeeds', 'Private note');
    await page.click('#student-form button[type="submit"]');
    await waitMessage(/was added as STU000000001/);
    const item = page.locator('#student-list .list-item').first();
    await item.waitFor();
    assert.ok((await item.textContent()).includes(XSS_NAME), 'the name is shown as text');
    assert.equal(rt.values('Students')[1][4], '5');
    assert.equal(rt.values('Students')[1][10], 'Private note');

    // Assignments tab: the category list comes from the settings.
    await tab('assignments');
    await page.click('text=Add Assignment');
    await page.waitForFunction(() => document.querySelectorAll('#category option').length === 4);
    await page.fill('#assignmentName', 'Fractions test');
    await page.selectOption('#category', 'Tests');
    await page.fill('#dueDate', '2026-03-01');
    await page.click('#assignment-form button[type="submit"]');
    await waitMessage(/"Fractions test" was added as ASG000000001/);
    await page.waitForSelector('#assignment-list .list-item');

    // Grades tab: record, then correct the same mark (one row, not two).
    await tab('grades');
    await page.waitForFunction(() => document.querySelectorAll('#grade-student option').length === 2 && document.querySelectorAll('#grade-assignment option').length === 2);
    await page.selectOption('#grade-student', 'STU000000001');
    await page.selectOption('#grade-assignment', 'ASG000000001');
    assert.equal(await page.inputValue('#total-points'), '100', 'total points come from the assignment');
    await page.fill('#score', '60');
    await page.click('#grade-form button[type="submit"]');
    await waitMessage(/Recorded .*60\/100 \(60%/);
    await page.selectOption('#grade-student', 'STU000000001');
    await page.selectOption('#grade-assignment', 'ASG000000001');
    await page.fill('#score', '65');
    await page.click('#grade-form button[type="submit"]');
    await waitMessage(/Corrected .*65\/100 \(65%/);
    assert.equal(rt.values('Grades').length, 2, 'one header row and one mark');

    // Attendance tab.
    await tab('attendance');
    await page.waitForFunction(() => document.querySelectorAll('#attendance-student option').length === 2);
    await page.selectOption('#attendance-student', 'STU000000001');
    await page.fill('#attendance-date', '2026-03-02');
    await page.selectOption('#attendance-status', 'Tardy');
    await page.fill('#tardiness', '10');
    await page.click('#attendance-form button[type="submit"]');
    await waitMessage(/Recorded .* as Tardy on Mar 2, 2026/);

    // Overview: class average, attendance (tardy counts), at-risk banner and distribution.
    await tab('overview');
    await page.waitForFunction(() => document.getElementById('average-grade').textContent === '65%');
    assert.equal(await page.textContent('#attendance-rate'), '100%');
    assert.ok(await page.isVisible('#at-risk-warning'), 'the student is below the 75% threshold');
    await page.waitForSelector('#overview-chart .grade-row');
    await page.click('#flag-btn');
    await waitMessage(/Flagged 1 at-risk student/);
    assert.equal(rt.values('At-Risk Students').length, 2);

    // One student's progress.
    await tab('students');
    await page.locator('#student-list .list-item').first().click();
    await page.click('#view-student-btn');
    await page.waitForFunction(() => /65\.0%/.test(document.getElementById('student-weighted').textContent));
    assert.match(await page.textContent('#student-grades'), /Fractions test/);
    assert.match(await page.textContent('#student-attendance'), /Excused/);
    await page.click('#student-progress-modal >> text=Generate Report');
    await waitMessage(/Progress report generated for/);
    await page.click('#student-progress-modal >> text=Close');

    // Reports tab: all reports, weighted summary, export.
    await tab('reports');
    await page.click('#report-all-btn');
    await waitMessage(/Generated progress reports for 1 student/);
    assert.ok(rt.values('Progress Reports').some(row => row[0] === 'Class / school year:' && row[1] === 'Year 5'));
    await page.click('text=Weighted Grade Summary');
    await page.waitForFunction(() => /65\.0%/.test(document.getElementById('weighted-summary').textContent));
    await page.click('#export-btn');
    await page.waitForSelector('#export-column-list input');
    assert.equal(await page.isChecked('.export-column[value="Special Needs"]'), false, 'private columns are unticked');
    assert.equal(await page.isChecked('.export-column[value="First Name"]'), true);
    await page.click('#export-confirm-btn');
    await waitMessage(/Exported to "ProgressFlow Exports"/);
    assert.equal(rt.state.created.filter(created => created.type === 'driveFile').length, 1);
    const csv = rt.eval('(() => { const files = DriveApp.getFiles(); return files.next().getBlob().getDataAsString(); })()');
    assert.doesNotMatch(csv, /Private note/);

    assert.equal(await page.evaluate(() => window.__xss), undefined, 'no injected script ran');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});
