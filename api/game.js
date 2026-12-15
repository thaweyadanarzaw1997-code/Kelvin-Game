const { google } = require('googleapis');

const TIMEZONE_OFFSET_MS = 6.5 * 60 * 60 * 1000; // Asia/Yangon (UTC+6:30)
let sheetsInitialized = false;

// ==========================================
// GOOGLE SHEETS & AUTH CLIENTS
// ==========================================
function getSheetsClient() {
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  const rawKey = process.env.GOOGLE_PRIVATE_KEY;

  if (!email || !rawKey) {
    throw new Error('Google Service Account Environment Variables မပြည့်စုံပါ။');
  }

  const privateKey = rawKey.replace(/\\n/g, '\n');
  const auth = new google.auth.JWT({
    email,
    key: privateKey,
    scopes: ['https://www.googleapis.com/auth/spreadsheets']
  });

  return google.sheets({ version: 'v4', auth });
}

async function verifyGoogleToken(idToken) {
  const clientId = process.env.GOOGLE_CLIENT_ID;
  if (!clientId) throw new Error('GOOGLE_CLIENT_ID မထည့်ရသေးပါ။');

  try {
    const oauthClient = new google.auth.OAuth2(clientId);
    const ticket = await oauthClient.verifyIdToken({
      idToken,
      audience: clientId
    });
    const payload = ticket.getPayload();
    if (!payload || !payload.email_verified) return null;

    return {
      email: String(payload.email).toLowerCase().trim(),
      name: payload.name || 'Customer',
      picture: payload.picture || ''
    };
  } catch (err) {
    return null;
  }
}

// ==========================================
// AUTO SETUP SHEETS (Tab 4 ခု အလိုအလျောက်ဆောက်ရန်)
// ==========================================
async function ensureSheetsReady(sheets, spreadsheetId) {
  if (sheetsInitialized) return;

  const meta = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties.title'
  });

  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  const required = ['Config', 'Users', 'Spin_Logs', 'Gift_Claims'];
  const missing = required.filter((name) => !existing.includes(name));

  if (missing.length > 0) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: missing.map((title) => ({ addSheet: { properties: { title } } }))
      }
    });
  }

  const adminDefault = process.env.ADMIN_EMAILS || '';

  if (missing.includes('Config')) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: 'Config!A1:C12',
      valueInputOption: 'RAW',
      requestBody: {
        values: [
          ['Key', 'Value', 'Description'],
          ['Perfume_Name', 'Signature Eau de Parfum', 'Spin Wheel တွင် ပြမည့် ရေမွှေးနာမည်'],
          ['Perfume_Subtitle', '3ml Decant Gift Challenge', 'ရေမွှေးအောက်မှ စာသားအတို'],
          ['Perfume_Image', 'https://images.unsplash.com/photo-1594035910387-fea47794261f?w=500&q=80', 'ရေမွှေးပုံ Direct URL'],
          ['Daily_Token', 50, 'တစ်ရက်လျှင် ရမည့် Token'],
          ['Max_Token', 200, 'အများဆုံး သိမ်းထားနိုင်မည့် Token'],
          ['Target_ML', 3, 'လက်ဆောင်ရရန် ပြည့်ရမည့် ml'],
          ['Weight_01', 55, '0.1ml (base) ပေါက်နိုင်ခြေ'],
          ['Weight_025', 27, '0.25ml (base) ပေါက်နိုင်ခြေ'],
          ['Weight_05', 13, '0.5ml (base) ပေါက်နိုင်ခြေ'],
          ['Weight_1', 5, '1.0ml (base) ပေါက်နိုင်ခြေ'],
          ['Admin_Emails', adminDefault, 'Admin Gmail များ (comma ခံ၍)']
        ]
      }
    });
  }

  if (missing.includes('Users')) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: 'Users!A1:H1',
      valueInputOption: 'RAW',
      requestBody: {
        values: [['Email', 'Name', 'Picture', 'Tokens', 'Total_ML', 'Last_Claim_Date', 'Total_Spins', 'Joined_At']]
      }
    });
  }

  if (missing.includes('Spin_Logs')) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: 'Spin_Logs!A1:G1',
      valueInputOption: 'RAW',
      requestBody: {
        values: [['Timestamp', 'Email', 'Tier_Tokens', 'Perfume_Name', 'Won_ML', 'Balance_Tokens', 'Balance_ML']]
      }
    });
  }

  if (missing.includes('Gift_Claims')) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: 'Gift_Claims!A1:I1',
      valueInputOption: 'RAW',
      requestBody: {
        values: [['Claim_Code', 'Timestamp', 'Email', 'Name', 'Phone', 'Note_Address', 'Perfume_Name', 'Claimed_ML', 'Status']]
      }
    });
  }

  sheetsInitialized = true;
}

// ==========================================
// DATA HELPERS
// ==========================================
function getYangonNow() {
  const shifted = new Date(Date.now() + TIMEZONE_OFFSET_MS);
  const iso = shifted.toISOString();
  return {
    today: iso.slice(0, 10),
    timestamp: iso.slice(0, 19).replace('T', ' ')
  };
}

function round2(n) {
  return Math.round(Number(n) * 100) / 100;
}

async function getConfigMap(sheets, spreadsheetId) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Config!A2:B50'
  });
  const rows = res.data.values || [];
  const map = {};
  for (const r of rows) {
    if (r[0]) map[String(r[0]).trim()] = r[1] !== undefined ? r[1] : '';
  }
  return map;
}

function publicConfig(c) {
  return {
    Perfume_Name: c.Perfume_Name || 'Signature Perfume',
    Perfume_Subtitle: c.Perfume_Subtitle || '3ml Decant Gift Challenge',
    Perfume_Image: c.Perfume_Image || '',
    Daily_Token: Number(c.Daily_Token || 50),
    Max_Token: Number(c.Max_Token || 200),
    Target_ML: Number(c.Target_ML || 3)
  };
}

function checkIsAdmin(email, sheetAdmins) {
  const combined = `${process.env.ADMIN_EMAILS || ''},${sheetAdmins || ''}`;
  const list = combined
    .toLowerCase()
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  return list.includes(email.toLowerCase());
}

async function getOrCreateUser(sheets, spreadsheetId, googleUser) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Users!A2:H10000'
  });
  const rows = res.data.values || [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0] || '').toLowerCase().trim() === googleUser.email) {
      const rowNum = i + 2;
      if (r[1] !== googleUser.name || r[2] !== googleUser.picture) {
        await sheets.spreadsheets.values.update({
          spreadsheetId,
          range: `Users!B${rowNum}:C${rowNum}`,
          valueInputOption: 'RAW',
          requestBody: { values: [[googleUser.name, googleUser.picture]] }
        });
      }
      return {
        row: rowNum,
        data: {
          email: googleUser.email,
          name: googleUser.name,
          picture: googleUser.picture,
          tokens: Number(r[3] || 0),
          totalMl: round2(Number(r[4] || 0)),
          lastClaimDate: String(r[5] || '').trim(),
          totalSpins: Number(r[6] || 0)
        }
      };
    }
  }

  // New user
  const { timestamp } = getYangonNow();
  await sheets.spreadsheets.values.append({
    spreadsheetId,
    range: 'Users!A:H',
    valueInputOption: 'RAW',
    insertDataOption: 'INSERT_ROWS',
    requestBody: {
      values: [[googleUser.email, googleUser.name, googleUser.picture, 0, 0, '', 0, timestamp]]
    }
  });

  return {
    row: rows.length + 2,
    data: {
      email: googleUser.email,
      name: googleUser.name,
      picture: googleUser.picture,
      tokens: 0,
      totalMl: 0,
      lastClaimDate: '',
      totalSpins: 0
    }
  };
}

async function getUserClaims(sheets, spreadsheetId, email) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Gift_Claims!A2:I10000'
  });
  const rows = res.data.values || [];
  const list = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (String(r[2] || '').toLowerCase().trim() === email) {
      list.push({
        code: r[0] || '',
        time: r[1] || '',
        perfume: r[6] || '',
        ml: r[7] || 3,
        status: r[8] || 'Pending'
      });
    }
    if (list.length >= 10) break;
  }
  return list;
}

async function getAllClaims(sheets, spreadsheetId, limit = 50) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: 'Gift_Claims!A2:I10000'
  });
  const rows = res.data.values || [];
  const list = [];
  for (let i = rows.length - 1; i >= 0 && list.length < limit; i--) {
    const r = rows[i];
    list.push({
      code: r[0] || '',
      time: r[1] || '',
      email: r[2] || '',
      name: r[3] || '',
      phone: r[4] || '',
      note: r[5] || '',
      perfume: r[6] || '',
      ml: r[7] || 3,
      status: r[8] || 'Pending'
    });
  }
  return list;
}

// ==========================================
// MAIN VERCEL HANDLER
// ==========================================
module.exports = async function handler(req, res) {
  // CORS Headers (Odoo / Custom Domain များမှ ခေါ်သုံးနိုင်ရန်)
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  try {
    const spreadsheetId = process.env.SPREADSHEET_ID;
    if (!spreadsheetId) {
      return res.status(500).json({ ok: false, error: 'SPREADSHEET_ID မထည့်ရသေးပါ။' });
    }

    const sheets = getSheetsClient();
    await ensureSheetsReady(sheets, spreadsheetId);

    // GET: Public Config ယူရန်
    if (req.method === 'GET') {
      const config = await getConfigMap(sheets, spreadsheetId);
      return res.status(200).json({ ok: true, config: publicConfig(config) });
    }

    if (req.method !== 'POST') {
      return res.status(405).json({ ok: false, error: 'Method not allowed' });
    }

    const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
    const { action, idToken } = body;

    if (!idToken) {
      return res.status(200).json({ ok: false, code: 'AUTH_REQUIRED', error: 'Google ဖြင့် အရင်ဝင်ရောက်ပေးပါ။' });
    }

    const googleUser = await verifyGoogleToken(idToken);
    if (!googleUser) {
      return res.status(200).json({ ok: false, code: 'AUTH_EXPIRED', error: 'Login သက်တမ်းကုန်သွားပါပြီ။ Google ဖြင့် ပြန်ဝင်ပေးပါ။' });
    }

    const config = await getConfigMap(sheets, spreadsheetId);
    const isAdmin = checkIsAdmin(googleUser.email, config.Admin_Emails);
    const { today, timestamp } = getYangonNow();

    // 1. INIT
    if (action === 'init') {
      const userObj = await getOrCreateUser(sheets, spreadsheetId, googleUser);
      const myClaims = await getUserClaims(sheets, spreadsheetId, googleUser.email);
      return res.status(200).json({
        ok: true,
        user: userObj.data,
        canClaimDaily: userObj.data.lastClaimDate !== today,
        config: isAdmin ? config : publicConfig(config),
        isAdmin,
        myClaims
      });
    }

    // 2. CLAIM DAILY TOKENS (+50, Max 200)
    if (action === 'claimDaily') {
      const userObj = await getOrCreateUser(sheets, spreadsheetId, googleUser);
      const dailyToken = Number(config.Daily_Token || 50);
      const maxToken = Number(config.Max_Token || 200);

      if (userObj.data.lastClaimDate === today) {
        return res.status(200).json({ ok: false, error: 'ဒီနေ့အတွက် Token 50 ယူပြီးပါပြီ။ မနက်ဖြန်မှ ထပ်ယူနိုင်ပါမည်။' });
      }
      if (userObj.data.tokens >= maxToken) {
        return res.status(200).json({ ok: false, error: `Token ${maxToken} ပြည့်နေပြီဖြစ်၍ အရင်လှည့်သုံးပြီးမှ ယူပါ။` });
      }

      const added = Math.min(dailyToken, maxToken - userObj.data.tokens);
      const newTokens = userObj.data.tokens + added;

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Users!D${userObj.row}:F${userObj.row}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[newTokens, userObj.data.totalMl, today]] }
      });

      userObj.data.tokens = newTokens;
      userObj.data.lastClaimDate = today;

      return res.status(200).json({
        ok: true,
        addedTokens: added,
        user: userObj.data,
        canClaimDaily: false
      });
    }

    // 3. SPIN WHEEL (25 / 50 / 100 Tokens)
    if (action === 'spin') {
      const tier = Number(body.tier);
      const validTiers = { 25: 1, 50: 2, 100: 4 };
      if (!validTiers[tier]) {
        return res.status(200).json({ ok: false, error: 'Token 25, 50 သို့မဟုတ် 100 ကိုသာ ရွေးချယ်နိုင်ပါသည်။' });
      }

      const userObj = await getOrCreateUser(sheets, spreadsheetId, googleUser);
      if (userObj.data.tokens < tier) {
        return res.status(200).json({ ok: false, error: `Token မလုံလောက်ပါ။ (လက်ရှိ Token: ${userObj.data.tokens})` });
      }

      const w01 = Math.max(0, Number(config.Weight_01 || 55));
      const w025 = Math.max(0, Number(config.Weight_025 || 27));
      const w05 = Math.max(0, Number(config.Weight_05 || 13));
      const w1 = Math.max(0, Number(config.Weight_1 || 5));
      const totalW = w01 + w025 + w05 + w1;

      const rand = Math.random() * (totalW > 0 ? totalW : 100);
      let baseMl = 0.1;
      if (rand < w01) baseMl = 0.1;
      else if (rand < w01 + w025) baseMl = 0.25;
      else if (rand < w01 + w025 + w05) baseMl = 0.5;
      else baseMl = 1.0;

      // Wheel 8 slices: [0.1, 0.25, 0.1, 0.5, 0.1, 0.25, 0.1, 1.0]
      const sliceMap = { 0.1: [0, 2, 4, 6], 0.25: [1, 5], 0.5: [3], 1.0: [7] };
      const candidates = sliceMap[baseMl];
      const sliceIndex = candidates[Math.floor(Math.random() * candidates.length)];

      const multiplier = validTiers[tier];
      const wonMl = round2(baseMl * multiplier);

      const newTokens = userObj.data.tokens - tier;
      const newTotalMl = round2(userObj.data.totalMl + wonMl);
      const newSpins = userObj.data.totalSpins + 1;

      await Promise.all([
        sheets.spreadsheets.values.update({
          spreadsheetId,
          range: `Users!D${userObj.row}:G${userObj.row}`,
          valueInputOption: 'RAW',
          requestBody: { values: [[newTokens, newTotalMl, userObj.data.lastClaimDate, newSpins]] }
        }),
        sheets.spreadsheets.values.append({
          spreadsheetId,
          range: 'Spin_Logs!A:G',
          valueInputOption: 'RAW',
          insertDataOption: 'INSERT_ROWS',
          requestBody: {
            values: [[timestamp, googleUser.email, tier, config.Perfume_Name, wonMl, newTokens, newTotalMl]]
          }
        })
      ]);

      userObj.data.tokens = newTokens;
      userObj.data.totalMl = newTotalMl;
      userObj.data.totalSpins = newSpins;

      return res.status(200).json({
        ok: true,
        sliceIndex,
        baseMl,
        multiplier,
        wonMl,
        perfumeName: config.Perfume_Name,
        user: userObj.data
      });
    }

    // 4. CLAIM 3ML GIFT
    if (action === 'claimGift') {
      const phone = String(body.phone || '').trim();
      const note = String(body.note || '').trim();
      if (phone.length < 7) {
        return res.status(200).json({ ok: false, error: 'ဆက်သွယ်ရန် ဖုန်းနံပါတ် မှန်ကန်စွာ ဖြည့်ပေးပါ။' });
      }

      const targetMl = Number(config.Target_ML || 3);
      const userObj = await getOrCreateUser(sheets, spreadsheetId, googleUser);

      if (userObj.data.totalMl < targetMl) {
        return res.status(200).json({ ok: false, error: `${targetMl}ml မပြည့်သေးပါ။ (လက်ရှိ: ${userObj.data.totalMl}ml)` });
      }

      const remainingMl = round2(userObj.data.totalMl - targetMl);
      const claimCode = 'GIFT-' + Math.random().toString(36).substring(2, 8).toUpperCase();

      await Promise.all([
        sheets.spreadsheets.values.update({
          spreadsheetId,
          range: `Users!E${userObj.row}`,
          valueInputOption: 'RAW',
          requestBody: { values: [[remainingMl]] }
        }),
        sheets.spreadsheets.values.append({
          spreadsheetId,
          range: 'Gift_Claims!A:I',
          valueInputOption: 'RAW',
          insertDataOption: 'INSERT_ROWS',
          requestBody: {
            values: [[claimCode, timestamp, googleUser.email, googleUser.name, phone, note, config.Perfume_Name, targetMl, 'Pending']]
          }
        })
      ]);

      userObj.data.totalMl = remainingMl;
      const myClaims = await getUserClaims(sheets, spreadsheetId, googleUser.email);

      return res.status(200).json({
        ok: true,
        claimCode,
        perfumeName: config.Perfume_Name,
        user: userObj.data,
        myClaims
      });
    }

    // 5. ADMIN: UPDATE CONFIG
    if (action === 'adminUpdateConfig') {
      if (!isAdmin) return res.status(403).json({ ok: false, error: 'Admin ခွင့်ပြုချက် မရှိပါ။' });

      const updates = body.updates || {};
      const allowedKeys = [
        'Perfume_Name', 'Perfume_Subtitle', 'Perfume_Image',
        'Weight_01', 'Weight_025', 'Weight_05', 'Weight_1'
      ];

      const cfgRes = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'Config!A2:B50'
      });
      const rows = cfgRes.data.values || [];
      const updatedRows = rows.map((r) => {
        const key = String(r[0] || '').trim();
        if (allowedKeys.includes(key) && updates[key] !== undefined) {
          return [key, updates[key]];
        }
        return [r[0] || '', r[1] !== undefined ? r[1] : ''];
      });

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Config!A2:B${updatedRows.length + 1}`,
        valueInputOption: 'RAW',
        requestBody: { values: updatedRows }
      });

      const newConfig = await getConfigMap(sheets, spreadsheetId);
      return res.status(200).json({ ok: true, config: newConfig });
    }

    // 6. ADMIN: GET ALL CLAIMS
    if (action === 'adminGetClaims') {
      if (!isAdmin) return res.status(403).json({ ok: false, error: 'Admin ခွင့်ပြုချက် မရှိပါ။' });
      const claims = await getAllClaims(sheets, spreadsheetId, 50);
      return res.status(200).json({ ok: true, claims });
    }

    // 7. ADMIN: MARK CLAIM STATUS
    if (action === 'adminMarkClaim') {
      if (!isAdmin) return res.status(403).json({ ok: false, error: 'Admin ခွင့်ပြုချက် မရှိပါ။' });

      const targetCode = String(body.claimCode || '').trim();
      const status = String(body.status || 'Delivered').trim();

      const cRes = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'Gift_Claims!A2:A10000'
      });
      const rows = cRes.data.values || [];
      let foundRow = -1;
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === targetCode) {
          foundRow = i + 2;
          break;
        }
      }

      if (foundRow === -1) {
        return res.status(200).json({ ok: false, error: 'Claim Code ရှာမတွေ့ပါ။' });
      }

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Gift_Claims!I${foundRow}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[status]] }
      });

      const claims = await getAllClaims(sheets, spreadsheetId, 50);
      return res.status(200).json({ ok: true, claims });
    }

    return res.status(400).json({ ok: false, error: 'Invalid action' });

  } catch (err) {
    console.error('API Error:', err);
    return res.status(500).json({ ok: false, error: err.message || 'Server error' });
  }
};
