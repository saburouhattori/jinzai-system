// =========================================================
// 管理者専用：案件単価・備考の設定および外部「支払い管理」連動 (10b_案件単価管理.gs)
// ※ 金額・備考データは「人材事業_総合シート」内には一切保持せず、
//   外部シート（海外ミャンマー管理リスト【Funtoco】）の非表示シート「案件単価」および「支払い管理」で管理します。
// =========================================================

/**
 * 金額入力値（全角数字・カンマ・円記号など）を半角数字のみの文字列に正規化するヘルパー関数
 */
function normalizePriceAmount_(val) {
  if (val === null || val === undefined || val === "") return "";
  const half = String(val)
    .replace(/[０-９]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0))
    .replace(/[,，円¥￥\s　]/g, '')
    .trim();
  if (half === "") return "";
  const num = Number(half);
  if (isNaN(num) || num < 0) {
    throw new Error(`金額の数値が不正です: ${val}`);
  }
  return String(Math.round(num));
}

/**
 * 外部スプレッドシート内の非表示シート「案件単価」を取得（未作成時は自動生成して非表示化）するヘルパー関数
 */
function getOrCreateJobPriceSheet_(targetSS) {
  let sheet = targetSS.getSheetByName(EXTERNAL_SHEET_JOB_PRICE);
  if (!sheet) {
    sheet = targetSS.insertSheet(EXTERNAL_SHEET_JOB_PRICE, targetSS.getSheets().length);
    const headers = ['案件ID', '事業者名', '技能分野', '基本金額', '備考', '更新日時'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#3c4043')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
    SpreadsheetApp.flush();
  } else if (!sheet.isSheetHidden()) {
    sheet.hideSheet();
  }
  return sheet;
}

/**
 * 外部「案件単価」シートが存在する場合、案件IDごとの基本金額・備考マップを読み取るヘルパー関数
 * ※ シート未作成時は新規作成せず空の Map を返します。
 * @return {Map} key: JOB-XXXX -> { rowNum, amount, note }
 */
function readJobPriceMap_(targetSS) {
  const map = new Map();
  const sheet = targetSS.getSheetByName(EXTERNAL_SHEET_JOB_PRICE);
  if (!sheet || sheet.getLastRow() < 2) return map;

  const colMap = getMasterColumnMap(sheet);
  const idIdx = colMap['案件ID'] ? colMap['案件ID'] - 1 : 0;
  const amtIdx = colMap['基本金額'] ? colMap['基本金額'] - 1 : 3;
  const noteIdx = colMap['備考'] ? colMap['備考'] - 1 : 4;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const jId = String(data[i][idIdx] || "").trim().toUpperCase();
    if (!jId) continue;
    const rawAmt = data[i][amtIdx];
    const amtStr = (rawAmt !== null && rawAmt !== undefined && String(rawAmt).trim() !== "")
      ? normalizePriceAmount_(rawAmt)
      : "";
    const noteStr = (data[i][noteIdx] !== null && data[i][noteIdx] !== undefined)
      ? String(data[i][noteIdx]).normalize('NFC').trim()
      : "";
    map.set(jId, {
      rowNum: i + 1,
      amount: amtStr,
      note: noteStr
    });
  }
  return map;
}

/**
 * フロントエンド用：全案件リスト（金額の設定状況バッジ付き・新しい案件順）を取得する関数
 */
function getJobPriceList() {
  let targetSS;
  try {
    targetSS = SpreadsheetApp.openById(EXTERNAL_SS_ID_FUNTOCO);
    targetSS.getName();
  } catch (e) {
    throw new Error("アクセス制限：外部管理シートへのアクセス権限がありません。");
  }

  const jobSheet = getMasterSheet('案件管理');
  if (!jobSheet) throw new Error("「案件管理」シートが見つかりません。");

  const paySheet = targetSS.getSheetByName('支払い管理');
  const priceMap = readJobPriceMap_(targetSS);

  // 「支払い管理」シート上の案件別金額入力状況を集計
  const payStatsMap = new Map(); // JOB-XXXX -> { totalHired, pricedCount, amountsSet, isNoHireOnly }
  if (paySheet && paySheet.getLastRow() >= 2) {
    const pCol = getMasterColumnMap(paySheet);
    const pJobIdx = pCol['案件ID'] ? pCol['案件ID'] - 1 : -1;
    const pCandIdx = pCol['登録者ID'] ? pCol['登録者ID'] - 1 : -1;
    const pAmtIdx = pCol['金額'] ? pCol['金額'] - 1 : -1;

    if (pJobIdx !== -1 && pCandIdx !== -1) {
      const pData = paySheet.getDataRange().getValues();
      for (let i = 1; i < pData.length; i++) {
        const jId = String(pData[i][pJobIdx] || "").trim().toUpperCase();
        const cId = String(pData[i][pCandIdx] || "").trim();
        if (!jId && !cId) continue;
        if (!jId) continue;

        if (!payStatsMap.has(jId)) {
          payStatsMap.set(jId, { totalHired: 0, pricedCount: 0, amounts: new Set(), hasNoHireRow: false });
        }
        const st = payStatsMap.get(jId);
        if (cId === "採用者なし") {
          st.hasNoHireRow = true;
        } else if (cId) {
          st.totalHired++;
          const rawAmt = pAmtIdx !== -1 ? pData[i][pAmtIdx] : "";
          const amtStr = (rawAmt !== null && rawAmt !== undefined && String(rawAmt).trim() !== "")
            ? String(rawAmt).replace(/[,，円¥￥\s　]/g, '').trim()
            : "";
          if (amtStr !== "") {
            st.pricedCount++;
            st.amounts.add(amtStr);
          }
        }
      }
    }
  }

  const jData = jobSheet.getDataRange().getValues();
  const jCol = getMasterColumnMap(jobSheet);
  const jIdIdx = jCol['案件ID'] ? jCol['案件ID'] - 1 : 0;
  const jStIdx = jCol['ステータス'] ? jCol['ステータス'] - 1 : -1;
  const jCompIdx = jCol['事業者名'] ? jCol['事業者名'] - 1 : -1;
  const jSkillIdx = jCol['技能分野'] ? jCol['技能分野'] - 1 : -1;
  const jDetailIdx = jCol['面接結果詳細'] ? jCol['面接結果詳細'] - 1 : -1;

  const formatYen = (numStr) => {
    if (!numStr) return "";
    const n = Number(numStr);
    return isNaN(n) ? numStr : n.toLocaleString('ja-JP') + "円";
  };

  const list = [];
  for (let i = 1; i < jData.length; i++) {
    const jobId = String(jData[i][jIdIdx] || "").trim().toUpperCase();
    if (!jobId) continue;

    const status = jStIdx !== -1 ? String(jData[i][jStIdx] || "").trim() : "";
    const compStr = jCompIdx !== -1 ? String(jData[i][jCompIdx] || "").normalize('NFC').replace(/\r?\n/g, '・').trim() : "";
    const skillStr = jSkillIdx !== -1 ? String(jData[i][jSkillIdx] || "").trim() : "";
    const detailStr = jDetailIdx !== -1 ? String(jData[i][jDetailIdx] || "").trim() : "";

    const hasHiredInJob = detailStr.includes('（採用）');
    const pStat = payStatsMap.get(jobId) || { totalHired: 0, pricedCount: 0, amounts: new Set(), hasNoHireRow: false };
    const preset = priceMap.get(jobId) || null;
    const hasPresetPrice = Boolean(preset && preset.amount !== "");

    // 採用者なしで終了・キャンセルとなった案件かどうか
    const isClosedWithoutHire = !hasHiredInJob && (status === "終了" || status === "キャンセル" || pStat.hasNoHireRow);

    let needsPrice = false;
    let badge = "";

    if (pStat.totalHired > 0) {
      if (pStat.pricedCount === pStat.totalHired) {
        const amtArr = Array.from(pStat.amounts);
        const priceLabel = amtArr.length === 1 ? formatYen(amtArr[0]) : "個別設定";
        badge = `【設定済：${priceLabel}】`;
        needsPrice = false;
      } else if (pStat.pricedCount > 0) {
        badge = `【一部未入力（${pStat.pricedCount}/${pStat.totalHired}名済）】`;
        needsPrice = true;
      } else if (hasPresetPrice) {
        badge = `【事前設定あり：${formatYen(preset.amount)} ※支払い管理未反映】`;
        needsPrice = true;
      } else {
        badge = `【金額未入力（採用${pStat.totalHired}名）】`;
        needsPrice = true;
      }
    } else if (isClosedWithoutHire) {
      badge = `【対象外（${status || '不調終了'}）】`;
      needsPrice = false;
    } else {
      // 面接前（未着手・面接準備）または採用直後で支払い管理へ未同期の案件
      if (hasPresetPrice) {
        badge = `【事前設定済：${formatYen(preset.amount)}】`;
        needsPrice = false;
      } else {
        badge = `【単価未設定（${status || '面接前'}）】`;
        needsPrice = true;
      }
    }

    const matchNum = jobId.match(/\d+/);
    const sortNum = matchNum ? parseInt(matchNum[0], 10) : 0;

    list.push({
      jobId: jobId,
      sortNum: sortNum,
      company: compStr,
      skill: skillStr,
      status: status,
      needsPrice: needsPrice,
      badge: badge,
      label: `${jobId} ｜ ${compStr} （${status || '未設定'}） ${badge}`
    });
  }

  // 新しい案件（番号が大きい案件）が上に来るよう降順ソート
  list.sort((a, b) => b.sortNum - a.sortNum);
  return list;
}

/**
 * 指定された案件の単価設定情報および「支払い管理」上の採用者行リストを取得する関数
 */
function getJobPriceDetail(jobId) {
  let targetSS;
  try {
    targetSS = SpreadsheetApp.openById(EXTERNAL_SS_ID_FUNTOCO);
    targetSS.getName();
  } catch (e) {
    throw new Error("アクセス制限：外部管理シートへのアクセス権限がありません。");
  }

  const cleanJobId = String(jobId || "").replace(/\s/g, '').toUpperCase();
  if (!cleanJobId) throw new Error("案件IDが指定されていません。");

  const details = getJobDetails(cleanJobId);
  if (!details) throw new Error(`案件 ${cleanJobId} が見つかりません。`);

  const companies = details.company ? details.company.split(/\r?\n/).map(c => c.normalize('NFC').trim()).filter(c => c) : [];
  const companyJoined = companies.join('・');

  // 案件管理上の採用者数を把握
  const hiredInJobSheet = [];
  const detailLines = (details.resultDetails || "").split(/\r?\n/).map(l => l.trim()).filter(l => l);
  let currComp = companies.length > 0 ? companies[0] : "";
  detailLines.forEach(line => {
    if (line.startsWith('【') && line.endsWith('】')) {
      currComp = line.slice(1, -1).normalize('NFC').trim();
    } else if (line.includes('（採用）')) {
      const m = line.match(/^(SD-\d+)(?:-(.*?))?（採用）$/i);
      if (m) {
        hiredInJobSheet.push({
          candidateId: m[1].toUpperCase(),
          name: m[2] ? m[2].trim() : "",
          company: currComp
        });
      }
    }
  });

  // 1. 「案件単価」シートの設定値を取得
  const priceMap = readJobPriceMap_(targetSS);
  const preset = priceMap.get(cleanJobId) || null;
  let baseAmount = preset ? preset.amount : "";
  let baseNote = preset ? preset.note : "";

  // 2. 「支払い管理」シート上の該当案件の採用者行を取得
  const paySheet = targetSS.getSheetByName('支払い管理');
  const paymentRows = [];
  if (paySheet && paySheet.getLastRow() >= 2) {
    const pCol = getMasterColumnMap(paySheet);
    const pJobIdx = pCol['案件ID'] ? pCol['案件ID'] - 1 : -1;
    const pCandIdx = pCol['登録者ID'] ? pCol['登録者ID'] - 1 : -1;
    const pNameIdx = pCol['名前'] ? pCol['名前'] - 1 : -1;
    const pCompIdx = pCol['事業者名'] ? pCol['事業者名'] - 1 : -1;
    const pStIdx = pCol['ステータス'] ? pCol['ステータス'] - 1 : -1;
    const pAmtIdx = pCol['金額'] ? pCol['金額'] - 1 : -1;
    const pNoteIdx = pCol['備考'] ? pCol['備考'] - 1 : -1;

    if (pJobIdx !== -1 && pCandIdx !== -1) {
      const pData = paySheet.getDataRange().getValues();
      for (let i = 1; i < pData.length; i++) {
        const rJobId = String(pData[i][pJobIdx] || "").trim().toUpperCase();
        const rCandId = String(pData[i][pCandIdx] || "").trim();
        if (rJobId !== cleanJobId || !rCandId || rCandId === "採用者なし") continue;

        const rawAmt = pAmtIdx !== -1 ? pData[i][pAmtIdx] : "";
        const amtStr = (rawAmt !== null && rawAmt !== undefined && String(rawAmt).trim() !== "")
          ? normalizePriceAmount_(rawAmt)
          : "";
        const noteStr = (pNoteIdx !== -1 && pData[i][pNoteIdx] !== null && pData[i][pNoteIdx] !== undefined)
          ? String(pData[i][pNoteIdx]).normalize('NFC').trim()
          : "";

        paymentRows.push({
          candidateId: rCandId.toUpperCase(),
          name: pNameIdx !== -1 ? String(pData[i][pNameIdx] || "").trim() : "",
          company: pCompIdx !== -1 ? String(pData[i][pCompIdx] || "").normalize('NFC').trim() : "",
          payStatus: pStIdx !== -1 ? String(pData[i][pStIdx] || "").trim() : "",
          amount: amtStr,
          note: noteStr
        });
      }
    }
  }

  // 「案件単価」シートに未登録だが「支払い管理」側に統一金額が入っている過去案件は初期値として補完表示
  if (baseAmount === "" && paymentRows.length > 0) {
    const existingAmts = [...new Set(paymentRows.map(r => r.amount).filter(a => a !== ""))];
    if (existingAmts.length === 1) {
      baseAmount = existingAmts[0];
    }
  }

  return {
    jobId: cleanJobId,
    status: details.status || "",
    company: companyJoined,
    multiCompany: companies.length > 1,
    skill: details.skill || "",
    interviewDate: details.interviewDate || "",
    offerDate: details.offerDate || "",
    baseAmount: baseAmount,
    baseNote: baseNote,
    hasPresetRow: Boolean(preset),
    hiredInJobCount: hiredInJobSheet.length,
    unSyncedHiredList: paymentRows.length === 0 ? hiredInJobSheet : [],
    paymentRows: paymentRows
  };
}

/**
 * 案件の基本金額・備考、および（存在する場合は）「支払い管理」シートの各採用者行の金額・備考を保存する関数
 */
function saveJobPriceData(payload) {
  let targetSS;
  try {
    targetSS = SpreadsheetApp.openById(EXTERNAL_SS_ID_FUNTOCO);
    targetSS.getName();
  } catch (e) {
    throw new Error("アクセス制限：外部管理シートへのアクセス権限がありません。");
  }

  if (!payload || !payload.jobId) throw new Error("案件IDが指定されていません。");
  const cleanJobId = String(payload.jobId).replace(/\s/g, '').toUpperCase();

  const details = getJobDetails(cleanJobId);
  if (!details) throw new Error(`案件 ${cleanJobId} が見つかりません。`);

  const companyJoined = details.company
    ? details.company.split(/\r?\n/).map(c => c.normalize('NFC').trim()).filter(c => c).join('・')
    : "";
  const skillStr = details.skill || "";

  const cleanBaseAmount = normalizePriceAmount_(payload.baseAmount);
  const cleanBaseNote = String(payload.baseNote || "").normalize('NFC').trim();
  const nowStr = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm:ss");

  // 1. 非表示シート「案件単価」への Upsert（基本金額・備考の保存）
  const priceSheet = getOrCreateJobPriceSheet_(targetSS);
  const priceMap = readJobPriceMap_(targetSS);
  const baseAmtCellVal = cleanBaseAmount !== "" ? Number(cleanBaseAmount) : "";
  const rowValues = [cleanJobId, companyJoined, skillStr, baseAmtCellVal, cleanBaseNote, nowStr];

  if (priceMap.has(cleanJobId)) {
    const targetRow = priceMap.get(cleanJobId).rowNum;
    priceSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    priceSheet.appendRow(rowValues);
  }

  // 2. 「支払い管理」シート側に対象案件の採用者行が存在する場合は「金額」「備考」のみを更新（他列は完全保護）
  const candRecords = Array.isArray(payload.paymentRows) ? payload.paymentRows : [];
  let updatedPayCount = 0;

  if (candRecords.length > 0) {
    const paySheet = targetSS.getSheetByName('支払い管理');
    if (!paySheet) throw new Error("外部シートに「支払い管理」が見つかりません。");

    const pCol = getMasterColumnMap(paySheet);
    if (!pCol['案件ID'] || !pCol['登録者ID'] || !pCol['金額'] || !pCol['備考']) {
      throw new Error("外部シート「支払い管理」に必須列（案件ID・登録者ID・金額・備考）が見つかりません。");
    }

    const pJobIdx = pCol['案件ID'] - 1;
    const pCandIdx = pCol['登録者ID'] - 1;
    const pAmtCol = pCol['金額'];
    const pNoteCol = pCol['備考'];

    const inputMap = new Map();
    candRecords.forEach(r => {
      if (!r || !r.candidateId) return;
      inputMap.set(String(r.candidateId).trim().toUpperCase(), {
        amount: normalizePriceAmount_(r.amount),
        note: String(r.note || "").normalize('NFC').trim()
      });
    });

    const pData = paySheet.getDataRange().getValues();
    for (let i = 1; i < pData.length; i++) {
      const rJobId = String(pData[i][pJobIdx] || "").trim().toUpperCase();
      const rCandId = String(pData[i][pCandIdx] || "").trim().toUpperCase();
      if (rJobId === cleanJobId && inputMap.has(rCandId)) {
        const item = inputMap.get(rCandId);
        const sheetRowNum = i + 1;
        const newAmtVal = item.amount !== "" ? Number(item.amount) : "";
        paySheet.getRange(sheetRowNum, pAmtCol).setValue(newAmtVal);
        paySheet.getRange(sheetRowNum, pNoteCol).setValue(item.note);
        updatedPayCount++;
      }
    }
  }

  SpreadsheetApp.flush();

  if (updatedPayCount > 0) {
    return `案件 ${cleanJobId} の単価設定、および「支払い管理」シートの採用者 ${updatedPayCount} 名分の金額・備考を保存しました。`;
  }
  return `案件 ${cleanJobId} の基本金額・備考を事前設定として保存しました。\n（採用確定後に「支払い管理シートへ同期」を実行すると自動反映されます）`;
}
