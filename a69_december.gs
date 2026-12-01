const A69_DECEMBER = {
  sourceId: "1jWI9TboYXU6nQB7iPI1q6twXCn3nW2byWJrNKCvqDw8",
  targetId: "1W55B3jsXN7KDz8Op0QEIjrgYeyMgnPQhUS1NfNoKCOo",
  templateId: 1073120273,
  workloadTab: "工作量统计（26年12月份）",
  rosterTab: "26年12月迪拜班表（更改务必先来信组长）",
  targetTab: "A69（12月）",
  days: 31,
  shifts: {B: "早班", J: "中班", R: "夜班"}
};

// Run once to create the sheet, or again to refresh its daily workload.
function createA69December() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const config = A69_DECEMBER;
    const source = SpreadsheetApp.openById(config.sourceId);
    const workload = source.getSheetByName(config.workloadTab);
    const roster = source.getSheetByName(config.rosterTab);
    if (!workload || !roster) throw new Error("找不到 12 月工作量表或 12 月班表");
    const workbook = SpreadsheetApp.openById(config.targetId);
    const existing = workbook.getSheetByName(config.targetTab);
    const workRows = workload.getRange("A1:AJ61").getValues();
    workRows[1] = workload.getRange("A2:AJ2").getDisplayValues()[0];
    const data = a69DecemberData_(workRows, roster.getDataRange().getDisplayValues());
    if (existing) {
      a69RefreshDecember_(existing, data);
      return existing.getSheetId();
    }
    const template = workbook.getSheets().find(sheet => sheet.getSheetId() === config.templateId);
    if (!template) throw new Error("找不到 11 月 A69 模板");
    const sheet = template.copyTo(workbook);
    try {
      a69WriteDecember_(sheet, data);
      SpreadsheetApp.flush();
      sheet.setName(config.targetTab);
      return sheet.getSheetId();
    } catch (error) {
      workbook.deleteSheet(sheet);
      throw error;
    }
  } finally {
    lock.releaseLock();
  }
}

// Run once to create the sheet and refresh it daily at 06:00 Beijing time.
function installA69DecemberRefresh() {
  const sheetId = createA69December();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (!ScriptApp.getProjectTriggers().some(trigger => trigger.getHandlerFunction() === "refreshA69DecemberDaily")) {
      ScriptApp.newTrigger("refreshA69DecemberDaily")
        .timeBased().atHour(6).everyDays(1).inTimezone("Asia/Shanghai").create();
    }
  } finally {
    lock.releaseLock();
  }
  return sheetId;
}

function refreshA69DecemberDaily() {
  // Catch December 31 after the source's overnight jobs, then retire the trigger.
  createA69December();
  if (Utilities.formatDate(new Date(), "Asia/Shanghai", "yyyy-MM-dd") >= "2027-01-02") {
    ScriptApp.getProjectTriggers()
      .filter(trigger => trigger.getHandlerFunction() === "refreshA69DecemberDaily")
      .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  }
}

function a69DecemberData_(workload, roster) {
  const config = A69_DECEMBER;
  const clean = value => String(value == null ? "" : value).trim();
  const dates = Array.from({length: config.days}, (_, index) => index + 1);
  const rosterHeader = roster.findIndex(row => ["工号", "姓名", "岗位名称"].every(label => row.includes(label)));
  if (rosterHeader < 0) throw new Error("12 月班表缺少工号、姓名或岗位名称表头");
  const header = roster[rosterHeader];
  const idColumn = header.indexOf("工号");
  const nameColumn = header.indexOf("姓名");
  const roleColumn = header.indexOf("岗位名称");
  const rosterDays = dates.map(day => a69DecemberDateIndex_(header, day, "班表"));
  const workDays = dates.map(day => a69DecemberDateIndex_(workload[1], day, "工作量表"));
  const sections = [2, 23, 44].map(start => {
    const byId = new Map();
    workload.slice(start, start + 17).forEach(row => {
      const id = clean(row[2]);
      if (!id || byId.has(id)) throw new Error("工作量表分区出现空白或重复工号");
      byId.set(id, row);
    });
    return byId;
  });
  const people = new Map();
  roster.slice(rosterHeader + 1).forEach(row => {
    if (clean(row[roleColumn]) !== "运营专员") return;
    const codes = rosterDays.map(index => clean(row[index]));
    if (!codes.some(Boolean)) return; // The roster repeats names in an empty secondary block.
    const id = clean(row[idColumn]);
    const name = clean(row[nameColumn]);
    if (!id || !name || people.has(id)) throw new Error("12 月班表出现空白或重复人员工号");
    const shiftCodes = [...new Set(codes.filter(code => config.shifts[code]))];
    const unknownCodes = codes.filter(code => code && code !== "▲" && !config.shifts[code]);
    if (shiftCodes.length !== 1 || unknownCodes.length) throw new Error("工号 " + id + " 的 12 月班次无唯一对应");
    const sourceRows = sections.map(byId => {
      const source = byId.get(id);
      if (!source || clean(source[1]).toUpperCase() !== name.toUpperCase()) {
        throw new Error("工作量表无法按工号和姓名匹配 " + id);
      }
      return source;
    });
    const daily = workDays.map((column, index) => {
      const values = sourceRows.map(source => source[column]).filter(value => value !== "" && value != null);
      if (values.some(value => typeof value !== "number" || !Number.isFinite(value))) {
        throw new Error("工号 " + id + " 的 12 月 " + dates[index] + " 日工作量不是数字");
      }
      const sum = values.reduce((total, value) => total + value, 0);
      if (codes[index] === "▲" && sum === 0) return "休息";
      return values.length ? sum : "";
    });
    people.set(id, {id, name, shift: config.shifts[shiftCodes[0]], daily});
  });
  if (!people.size) throw new Error("12 月班表找不到有排班的运营专员");
  const shiftOrder = ["早班", "中班", "夜班"];
  return shiftOrder.flatMap(shift => [...people.values()].filter(person => person.shift === shift));
}

function a69DecemberDateIndex_(header, day, table) {
  const matches = [];
  header.forEach((value, index) => {
    const match = String(value).trim().match(/^(?:(\d{4})[\/.-])?12(?:[\/.-]|月)(\d{1,2})日?$/);
    if (match && (!match[1] || Number(match[1]) === 2026) && Number(match[2]) === day) matches.push(index);
  });
  if (matches.length !== 1) throw new Error(table + "缺少唯一的 12 月 " + day + " 日列");
  return matches[0];
}

function a69WriteDecember_(sheet, people) {
  const summary = sheet.getRange(3, 1, sheet.getLastRow() - 2, 1).getDisplayValues()
    .findIndex(row => row[0].trim() === "汇总") + 3;
  if (summary < 4 || sheet.getRange("AH1").getDisplayValue() !== "月总工作量") {
    throw new Error("A69 模板结构已改变");
  }
  if (people.length > summary - 3) {
    sheet.insertRowsBefore(summary, people.length - (summary - 3));
  } else if (people.length < summary - 3) {
    sheet.deleteRows(people.length + 3, summary - 3 - people.length);
  }
  sheet.insertColumnBefore(34);
  const headerMerges = sheet.getRange("D1:AH1").getMergedRanges();
  headerMerges.forEach(range => range.breakApart());
  sheet.getRange("D1:AH1").merge().setValue("日期");
  sheet.setColumnWidth(34, sheet.getColumnWidth(33));
  sheet.getRange(2, 33, people.length + 1, 1)
    .copyTo(sheet.getRange(2, 34, people.length + 1, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.getRange(2, 4, 1, A69_DECEMBER.days).setValues([Array.from({length: A69_DECEMBER.days}, (_, i) => i + 1)]);
  sheet.getRange(3, 1, people.length, 38).clearContent();
  sheet.getRange(3, 2, people.length, 1).setNumberFormat("@");
  sheet.getRange(3, 1, people.length, 38).setValues(people.map((person, index) => {
    const row = index + 3;
    return [person.name, person.id, person.shift, ...person.daily,
      "=SUM(D" + row + ":AH" + row + ")", "", "", '=IF(OR(AJ' + row + '="",AI' + row + '=0),"",AJ' + row + '/AI' + row + ')'];
  }));
  sheet.getRange(3, 38, people.length, 1).setNumberFormat("0.00%");
  const end = people.length + 2;
  const summaries = ["早班", "中班", "夜班"].flatMap((shift, index) => {
    const row = end + 2 + index * 2;
    const shifts = "$C$3:$C$" + end;
    const totals = "$AI$3:$AI$" + end;
    return [
      ['=SUMIF(' + shifts + ',$A' + row + ',' + totals + ')'],
      ['=IFERROR(ROUND(C' + row + '/COUNTIF(' + shifts + ',$A' + row + ')*80%,0),0)']
    ];
  });
  sheet.getRange(end + 2, 3, summaries.length, 1).setFormulas(summaries);
}

function a69RefreshDecember_(sheet, people) {
  const days = sheet.getRange(2, 4, 1, A69_DECEMBER.days).getValues()[0];
  if (!days.every((day, index) => Number(day) === index + 1) ||
      sheet.getRange("AI1").getDisplayValue() !== "月总工作量") {
    throw new Error("A69（12月）日期或月总工作量列已改变");
  }
  const rows = sheet.getRange(3, 1, people.length + 1, 3).getDisplayValues();
  const byId = new Map(people.map(person => [person.id, person]));
  if (rows[people.length][0].trim() !== "汇总") throw new Error("A69（12月）人数已改变");
  const values = rows.slice(0, -1).map(([name, id, shift]) => {
    const person = byId.get(id.trim());
    if (!person || person.name.toUpperCase() !== name.trim().toUpperCase() || person.shift !== shift.trim()) {
      throw new Error("A69（12月）人员或班次已改变，请先核对工号 " + id);
    }
    byId.delete(person.id);
    return person.daily;
  });
  sheet.getRange(3, 4, values.length, A69_DECEMBER.days).setValues(values);
}
