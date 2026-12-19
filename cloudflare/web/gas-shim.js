// Stand-in for google.script.run, so the Apps Script UI (index.html) runs unchanged.
// Reads are computed in the browser by CommissionEngine (Code.gs) from the data
// snapshot; sign-in, passwords and Overdue saves go to the Cloudflare API.
(function () {
  'use strict';

  var REFRESH_MS = 60 * 1000;
  var state = { token: '', dataVersion: '', lastCheck: 0, loading: null };

  function apiError(message, status) {
    var error = new Error(message);
    error.status = status;
    return error;
  }

  async function api(path, options) {
    options = options || {};
    var headers = {};
    var token = options.token !== undefined ? options.token : state.token;
    if (token) headers.Authorization = 'Bearer ' + token;
    if (options.body !== undefined) headers['Content-Type'] = 'application/json';
    var response;
    try {
      response = await fetch(path, {
        method: options.method || 'GET',
        headers: headers,
        body: options.body === undefined ? undefined : JSON.stringify(options.body),
        cache: 'no-store'
      });
    } catch (error) {
      throw apiError('เชื่อมต่อ server ไม่ได้ กรุณาตรวจสอบอินเทอร์เน็ต', 0);
    }
    var data = null;
    try { data = await response.json(); } catch (error) { data = null; }
    if (!response.ok) throw apiError((data && data.message) || ('HTTP ' + response.status), response.status);
    return data;
  }

  // The calculation engine (built from Code.gs) is served only to signed-in users.
  var engineReady = null;
  function ensureEngine() {
    if (window.CommissionEngine) return Promise.resolve();
    if (engineReady) return engineReady;
    engineReady = (async function () {
      var response = await fetch('/api/engine', { headers: { Authorization: 'Bearer ' + state.token }, cache: 'no-store' });
      if (!response.ok) throw apiError('โหลดโปรแกรมคำนวณไม่สำเร็จ', response.status);
      var url = URL.createObjectURL(new Blob([await response.text()], { type: 'text/javascript' }));
      try {
        await new Promise(function (resolve, reject) {
          var script = document.createElement('script');
          script.src = url;
          script.onload = resolve;
          script.onerror = function () { reject(apiError('โหลดโปรแกรมคำนวณไม่สำเร็จ', 0)); };
          document.head.appendChild(script);
        });
      } finally {
        URL.revokeObjectURL(url);
      }
      if (!window.CommissionEngine) throw apiError('โหลดโปรแกรมคำนวณไม่สำเร็จ', 0);
    })();
    engineReady.catch(function () { engineReady = null; });
    return engineReady;
  }

  // Same format as the Apps Script cache: dates are {excelDate: ms}, empty cells null.
  function reviveSnapshot(key, value) {
    if (value === null) return undefined;
    return value && typeof value === 'object' && typeof value.excelDate === 'number'
      ? new Date(value.excelDate) : value;
  }

  async function refreshData(force) {
    if (!force && CommissionEngine.hasData() && Date.now() - state.lastCheck < REFRESH_MS) return;
    if (state.loading) return state.loading;
    state.loading = (async function () {
      var token = state.token;
      var snapshotRequest = fetch('/api/snapshot', {
        headers: { Authorization: 'Bearer ' + token },
        cache: 'no-cache' // revalidate with ETag; unchanged data comes from the browser cache
      });
      var approvals = await api('/api/approvals', { token: token });
      var response = await snapshotRequest;
      if (!response.ok) {
        var problem = null;
        try { problem = await response.json(); } catch (error) { problem = null; }
        throw apiError((problem && problem.message) || 'โหลดข้อมูลไม่สำเร็จ', response.status);
      }
      if (token !== state.token) throw apiError('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่', 401);
      var version = response.headers.get('ETag') || '';
      if (version && version === state.dataVersion && CommissionEngine.hasData()) {
        if (response.body) await response.body.cancel();
        CommissionEngine.setApprovals(approvals.rows);
      } else {
        var snapshot = JSON.parse(await response.text(), reviveSnapshot);
        var nts = snapshot.excel['Commission-NTS'] ? null : await api('/api/commission-nts', { token: token }).catch(function () { return null; });
        if (nts) snapshot.excel['Commission-NTS'] = nts.rows;
        window.myAccountUpdated = nts && nts.updated;
        CommissionEngine.load(snapshot, approvals.rows);
        state.dataVersion = version;
      }
      state.lastCheck = Date.now();
    })();
    try {
      await state.loading;
    } finally {
      state.loading = null;
    }
  }

  function requireSession(token) {
    if (!token || token !== state.token) throw apiError('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่', 401);
  }

  var handlers = {
    loginWithDashboard: async function (empId, password) {
      var result = await api('/api/login', { method: 'POST', body: { empId: empId, password: password }, token: '' });
      if (!result.success) return result;
      state.token = result.sessionToken;
      try {
        await ensureEngine();
        CommissionEngine.setSession(result.sessionToken, {
          empId: result.empId, loginType: result.loginType, visibleIds: result.visibleIds || []
        });
        await refreshData(true);
        var initialData = result.isAccount
          ? CommissionEngine.call('getOverdueData', [result.sessionToken])
          : CommissionEngine.call('getCommissionData', [result.sessionToken, true]);
        return Object.assign({}, result, {
          initialData: initialData,
          exportConfig: CommissionEngine.call('getExportConfig', []),
          updatedAt: CommissionEngine.call('getDataUpdate', [])
        });
      } catch (error) {
        console.error('loginWithDashboard:', error);
        await handlers.endCommissionSession(result.sessionToken);
        var noData = error && error.status === 404;
        return { success: false, message: noData ? error.message : 'เปิดหน้าสรุปไม่สำเร็จ กรุณาเข้าสู่ระบบอีกครั้ง' };
      }
    },

    endCommissionSession: async function (token) {
      if (window.CommissionEngine) CommissionEngine.endSession(token);
      if (token === state.token) state.token = '';
      try { await api('/api/logout', { method: 'POST', body: {}, token: token }); } catch (error) { /* already gone */ }
    },

    getDataUpdate: async function () {
      if (!window.CommissionEngine || !CommissionEngine.hasData()) return '';
      return CommissionEngine.call('getDataUpdate', []);
    },

    hasPassword: async function () {
      return true;
    },

    changePassword: async function (empId, oldPassword, newPassword) {
      return api('/api/password', { method: 'POST', body: { oldPassword: oldPassword, newPassword: newPassword } });
    },

    setNormalPassword: async function (empId, oldPassword, newPassword, token) {
      requireSession(token);
      return api('/api/password', { method: 'POST', body: { oldPassword: oldPassword, newPassword: newPassword } });
    },

    resetEmployeePassword: async function () {
      return { success: false, message: 'ระบบนี้ไม่มีบัญชีพนักงานทั่วไปแล้ว (ใช้ได้เฉพาะ Admin / Approver / บัญชี)' };
    },

    saveOverdueChanges: async function (items, token) {
      requireSession(token);
      if (!Array.isArray(items) || !items.length) throw apiError('ไม่มีรายการที่ต้องบันทึก', 400);
      await refreshData(false);
      var visible = new Map();
      CommissionEngine.call('getOverdueData', [token]).rows.forEach(function (row) {
        visible.set(CommissionEngine.overdueKey(row.docuNo, row.branch), row);
      });
      var payload = items.map(function (item) {
        if (!item || typeof item !== 'object') throw apiError('รายการไม่ถูกต้อง', 400);
        var bill = visible.get(CommissionEngine.overdueKey(item.docuNo, item.branch));
        if (!bill || !bill.docuNo || !bill.branch) throw apiError('ไม่พบบิล Overdue ในรายการที่เข้าถึงได้', 400);
        return Object.assign({}, item, {
          bill: {
            docuNo: bill.docuNo, branch: bill.branch, docuDate: bill.docuDate, custName: bill.custName,
            empName: bill.empName, period: bill.period, recpNo: bill.recpNo, recpDate: bill.recpDate,
            amnt: bill.amnt, delivDate: bill.delivDate
          }
        });
      });
      var result = await api('/api/overdue/save', { method: 'POST', body: { items: payload } });
      CommissionEngine.mergeApprovals(result.records);
      return { success: true, rows: result.rows };
    }
  };

  ['getCommissionData', 'getCommissionBreakdown', 'getCommissionBillDetails', 'getCommissionBillDetail',
    'getSaleSupportSummaryData', 'getTechnicianSummaryData', 'getTechnicianSourceData', 'getOverduePageData',
    'getIncentiveData', 'getIncomeHistory', 'getOverdueData', 'getReportData', 'getDetailData'].forEach(function (name) {
    handlers[name] = async function () {
      var args = Array.prototype.slice.call(arguments);
      requireSession(args[0]);
      await refreshData(false);
      return CommissionEngine.call(name, args);
    };
  });

  // google.script.run passes results through JSON-like serialization: Maps become {},
  // undefined fields disappear, and Date values are not allowed (sent as null here).
  function serialize(value) {
    if (value === undefined) return undefined;
    return JSON.parse(JSON.stringify(value, function (key, item) {
      return this[key] instanceof Date ? null : item;
    }));
  }

  function runner(onSuccess, onFailure, userObject) {
    return new Proxy({}, {
      get: function (_target, name) {
        if (name === 'withSuccessHandler') return function (fn) { return runner(fn, onFailure, userObject); };
        if (name === 'withFailureHandler') return function (fn) { return runner(onSuccess, fn, userObject); };
        if (name === 'withUserObject') return function (obj) { return runner(onSuccess, onFailure, obj); };
        if (typeof name !== 'string') return undefined;
        return function () {
          var args = Array.prototype.slice.call(arguments);
          var handler = handlers[name];
          Promise.resolve()
            .then(function () {
              if (!handler) throw apiError('ไม่รองรับฟังก์ชัน ' + name, 400);
              return handler.apply(null, args);
            })
            .then(function (result) {
              var output = serialize(result);
              if (onSuccess) setTimeout(function () { onSuccess(output, userObject); });
            }, function (error) {
              console.error(name + ':', error);
              var failure = error instanceof Error ? error : new Error(String(error));
              if (onFailure) setTimeout(function () { onFailure(failure, userObject); });
            });
        };
      }
    });
  }

  window.historyCommand = async function (body) {
    var result = await api('/api/history', {method: 'POST', body: body});
    if (result && result.updated && window.CommissionEngine) CommissionEngine.patchHistory(result.updated);
    return result;
  };
  window.google = window.google || {};
  window.google.script = { run: runner(null, null, undefined) };
})();
