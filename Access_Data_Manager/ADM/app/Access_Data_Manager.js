// Access_Data_Manager_ver0.0「Access_Data_Manager：画面・サーバ・起動の処理」
// 役割    ：ブラウザでは画面の処理、Node.jsではサーバと起動の処理を行う
// 起動方法：node Access_Data_Manager.js launch [local] ／ server [local] ／ check
'use strict';

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 全体の定数 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
const APP_NAME = 'Access_Data_Manager';
const APP_VERSION = '0.0';
const SCHEMA_VERSION = 1;
const HOST = '127.0.0.1';
const PORT = 8766;
//const SOURCE_ROOT = '\\\\サーバ名\\共有名\\ADM'; // 仮の値。確定後に差し替える
const SOURCE_ROOT = 'J:\\'; // テスト用の共有先（各PCでJ:に割り当てる）
const REQUEST_MAX_BYTES = 65536;
const REQUEST_TIMEOUT_MS = 15000;
const SESSION_IDLE_MS = 30 * 60 * 1000;
const LOGIN_MAX_FAILS = 5;
const LOGIN_LOCK_MS = 15 * 60 * 1000;
const PASSWORD_MIN_LENGTH = 8;
const PASSWORD_MAX_LENGTH = 64;
const USER_ID_PATTERN = /^[A-Za-z0-9_-]{1,20}$/;
const PAGE_SIZE = 50;
const ORDER_STATUSES = ['受付', '出荷済', '完了', 'キャンセル'];
const ORDER_SORT_KEYS = ['OrderID', 'OrderDate', 'CustomerName', 'ProductName', 'StaffName', 'Quantity', 'UnitPrice', 'Amount', 'Status'];
const HEARTBEAT_MS = 30 * 1000;
const LOCK_EXPIRE_MS = 3 * 60 * 1000;
const EDIT_IDLE_MS = 15 * 60 * 1000;
const EDIT_WARN_MS = 60 * 1000;
const ORDER_TABLE = 'T_Order';
const USER_TABLE = 'M_User';
const USER_ROLES = { user: '一般利用者', admin: '管理者' };
const NAME_MAX_LENGTH = 50;
const CHART_HEIGHT_PX = 320; // CSSの --chart-height と合わせる
const CHART_MAX_SERIES = 8; // CSSの系列の色数と合わせる
const DASHBOARD_MONTHS = 12;
const BACKUP_KEEP = 10;
const INIT_TIMEOUT_MS = 5 * 60 * 1000;
// マスタの項目（画面とサーバで共通）
const MASTERS = {
    M_Product: {
        idColumn: 'ProductID',
        fields: [
            { key: 'name', column: 'ProductName', label: '商品名', type: 'text' },
            { key: 'categoryId', column: 'CategoryID', label: '分類', type: 'ref', ref: 'M_Category' },
            { key: 'price', column: 'StandardPrice', label: '標準単価（円）', type: 'int', min: 0, max: 9999999 },
        ],
    },
    M_Category: { idColumn: 'CategoryID', fields: [{ key: 'name', column: 'CategoryName', label: '分類名', type: 'text' }] },
    M_Customer: {
        idColumn: 'CustomerID',
        fields: [
            { key: 'name', column: 'CustomerName', label: '顧客名', type: 'text' },
            { key: 'regionId', column: 'RegionID', label: '地域', type: 'ref', ref: 'M_Region' },
        ],
    },
    M_Staff: { idColumn: 'StaffID', fields: [{ key: 'name', column: 'StaffName', label: '担当者名', type: 'text' }] },
    M_Region: { idColumn: 'RegionID', fields: [{ key: 'name', column: 'RegionName', label: '地域名', type: 'text' }] },
    M_Target: {
        idColumn: 'TargetID',
        sortColumn: 'TargetMonth',
        fields: [
            { key: 'month', column: 'TargetMonth', label: '対象月', type: 'month' },
            { key: 'amount', column: 'TargetAmount', label: '目標金額（円）', type: 'int', min: 0, max: 99999999999 },
        ],
    },
};
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 全体の定数 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 共通関数 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 版番号を比較する（aが新しければ正の値）
function compareVersion(a, b) {
    const x = a.split('.').map(Number);
    const y = b.split('.').map(Number);
    for (let i = 0; i < Math.max(x.length, y.length); i++) {
        const diff = (x[i] || 0) - (y[i] || 0);
        if (diff !== 0) return diff;
    }
    return 0;
}

// 2桁にそろえる
function pad2(n) {
    return String(n).padStart(2, '0');
}

// 日時を yyyy-mm-dd hh:nn:ss にする
function formatDateTime(d) {
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())} ${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
}

// 値をAccessのSQL用の表記に変換する（想定外の型は拒否する）
function toSqlLiteral(value) {
    if (value === null) return 'NULL';
    if (typeof value === 'number' && Number.isFinite(value)) return String(value);
    if (typeof value === 'boolean') return value ? 'True' : 'False';
    if (value instanceof Date && !Number.isNaN(value.getTime())) return `#${formatDateTime(value)}#`;
    if (typeof value === 'string' && !value.includes('\u0000')) return `'${value.replace(/'/g, "''")}'`;
    throw new Error('SQLに使えない値です');
}

// 埋め込む値をすべて変換してSQLを組み立てる
function sql(strings, ...values) {
    return strings.reduce((out, part, i) => out + toSqlLiteral(values[i - 1]) + part);
}

// DBの真偽値を変換する
function toBool(v) {
    return v === true || v === 1 || v === -1 || v === '1';
}

// DBの接続文字列を作る
function connectionString(dbPath) {
    return `Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=${dbPath};`;
}

// 利用方法ごとの場所を返す（Node.js専用）
function getPaths(mode) {
    const path = require('node:path');
    const homeDir = path.join(process.env.LOCALAPPDATA, APP_NAME);
    const dataRoot = mode === 'local' ? homeDir : SOURCE_ROOT;
    return {
        homeDir,
        appDir: path.join(homeDir, 'app'),
        logDir: path.join(dataRoot, 'logs'),
        dataDir: path.join(dataRoot, 'data'),
        backupDir: path.join(dataRoot, 'backup'),
        dbPath: path.join(dataRoot, 'data', `${APP_NAME}.accdb`),
        sourceDir: path.join(SOURCE_ROOT, 'app'),
    };
}

// ログを追記する（個人情報は渡さない）
function writeLog(logDir, action, result) {
    const fs = require('node:fs');
    const path = require('node:path');
    const now = formatDateTime(new Date());
    try {
        fs.mkdirSync(logDir, { recursive: true });
        fs.appendFileSync(path.join(logDir, `ADM_${now.slice(0, 10).replace(/-/g, '_')}_${require('node:os').hostname()}.log`), `${now}\t${action}\t${result}\r\n`, 'utf8');
    } catch {
        // ログの失敗でアプリを止めないため無視する
    }
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 共通関数 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// PowerShellによるDB接続 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// PowerShell経由でAccessに接続する（Node.js専用）
function psOdbc() {
    const { spawn } = require('node:child_process');
    const PS_EXE = `${process.env.SystemRoot}\\System32\\WindowsPowerShell\\v1.0\\powershell.exe`;
    const PS_TIMEOUT_MS = 60 * 1000;
    // PowerShell側の固定の処理（二重引用符は使わない）
    const PS_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.Web.Extensions
$json = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$json.MaxJsonLength = [int]::MaxValue
$utf8 = New-Object System.Text.UTF8Encoding($false)
$culture = [Globalization.CultureInfo]::InvariantCulture
$conn = $null
$tx = $null
while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    $res = @{ ok = $true }
    try {
        $op = $line.Substring(0, 1)
        $text = $utf8.GetString([Convert]::FromBase64String($line.Substring(1)))
        if ($op -eq 'O') {
            if ($conn) { $conn.Dispose() }
            $tx = $null
            $conn = New-Object System.Data.Odbc.OdbcConnection($text)
            $conn.Open()
        } elseif ($null -eq $conn) {
            throw 'no connection'
        } elseif ($op -eq 'Q') {
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = $text
            if ($tx) { $cmd.Transaction = $tx }
            $reader = $cmd.ExecuteReader()
            $columns = [System.Collections.Generic.List[string]]::new()
            $rows = [System.Collections.Generic.List[object]]::new()
            for ($i = 0; $i -lt $reader.FieldCount; $i++) { $columns.Add($reader.GetName($i)) }
            while ($reader.Read()) {
                $values = [object[]]::new($reader.FieldCount)
                [void]$reader.GetValues($values)
                for ($i = 0; $i -lt $values.Length; $i++) {
                    if ($values[$i] -is [DBNull]) { $values[$i] = $null }
                    elseif ($values[$i] -is [datetime]) { $values[$i] = $values[$i].ToString('yyyy-MM-dd HH:mm:ss', $culture) }
                }
                $rows.Add($values)
            }
            $reader.Close()
            $res.columns = $columns.ToArray()
            $res.rows = $rows.ToArray()
            $res.count = $reader.RecordsAffected
            $cmd.Dispose()
        } elseif ($op -eq 'B') {
            $tx = $conn.BeginTransaction()
        } elseif ($op -eq 'C') {
            $tx.Commit()
            $tx = $null
        } elseif ($op -eq 'R') {
            $tx.Rollback()
            $tx = $null
        } elseif ($op -eq 'X') {
            $conn.Dispose()
            $conn = $null
            $tx = $null
            [System.Data.Odbc.OdbcConnection]::ReleaseObjectPool()
            [GC]::Collect()
        }
    } catch {
        $e = $_.Exception.GetBaseException()
        $state = ''
        if ($e -is [System.Data.Odbc.OdbcException] -and $e.Errors.Count -gt 0) { $state = $e.Errors[0].SQLState }
        $res = @{ ok = $false; state = $state; message = $e.Message }
    }
    [Console]::Out.WriteLine([Convert]::ToBase64String($utf8.GetBytes($json.Serialize($res))))
    [Console]::Out.Flush()
}
`;
    let worker = null;

    // 待機中はNode.jsの終了を妨げないようにする
    function setIdle(w, isIdle) {
        for (const handle of [w.child, w.child.stdin, w.child.stdout]) handle[isIdle ? 'unref' : 'ref']();
    }

    // PowerShellを起動する
    function startWorker() {
        const child = spawn(PS_EXE, ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', PS_SCRIPT], { windowsHide: true, stdio: ['pipe', 'pipe', 'ignore'] });
        const w = { child, pending: null, chunks: [], dead: false, tail: Promise.resolve() };
        const fail = () => {
            w.dead = true;
            if (w.pending) w.pending.reject(new Error('PowerShellとの通信が切れました'));
        };
        child.on('error', fail);
        child.on('exit', fail);
        child.stdin.on('error', fail);
        child.stdout.setEncoding('utf8');
        child.stdout.on('data', (chunk) => {
            w.chunks.push(chunk);
            if (!chunk.includes('\n') || !w.pending) return;
            const line = w.chunks.join('').trim();
            w.chunks = [];
            try {
                w.pending.resolve(JSON.parse(Buffer.from(line, 'base64').toString('utf8')));
            } catch (err) {
                w.pending.reject(err);
                child.kill();
            }
        });
        return w;
    }

    // 命令を1件送って応答を受け取る
    function sendNow(w, op, text) {
        return new Promise((resolve, reject) => {
            if (w.dead) {
                reject(new Error('PowerShellが終了しています'));
                return;
            }
            const timer = setTimeout(() => w.child.kill(), PS_TIMEOUT_MS);
            const finish = (done, value) => {
                clearTimeout(timer);
                w.pending = null;
                setIdle(w, true);
                done(value);
            };
            w.pending = { resolve: (value) => finish(resolve, value), reject: (err) => finish(reject, err) };
            setIdle(w, false);
            w.child.stdin.write(`${op}${Buffer.from(text, 'utf8').toString('base64')}\n`);
        });
    }

    // 命令を順番に実行し、失敗は例外にする
    function run(w, op, text = '') {
        const result = w.tail.then(() => sendNow(w, op, text)).then((res) => {
            if (res.ok) return res;
            throw Object.assign(new Error(res.message), { odbcErrors: [{ state: res.state, message: res.message }] });
        });
        w.tail = result.catch(() => {}); // 失敗しても後続を実行するため無視する
        return result;
    }

    return {
        // DBへ接続する
        async connect(connectionText) {
            if (!worker || worker.dead) worker = startWorker();
            const w = worker;
            await run(w, 'O', connectionText);
            return {
                async query(statement, params) {
                    if (params) throw new Error('?のパラメータは使えません');
                    const res = await run(w, 'Q', statement);
                    const rows = res.rows.map((values) => Object.fromEntries(res.columns.map((name, i) => [name, values[i]])));
                    rows.count = res.count;
                    return rows;
                },
                beginTransaction: () => run(w, 'B'),
                commit: () => run(w, 'C'),
                rollback: async () => { if (!w.dead) await run(w, 'R'); },
                close: async () => { if (!w.dead) await run(w, 'X'); },
            };
        },
    };
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// PowerShellによるDB接続 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 画面の処理 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
function runBrowser() {
    // ***********************************************************************************************************************************************
    // 定数と変数 開始
    // ***********************************************************************************************************************************************
    const TOKEN_KEY = 'admToken';
    const viewLoaders = {};
    let currentUser = null;
    let noticeTimer = 0;
    // ***********************************************************************************************************************************************
    // 定数と変数 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 画面の共通処理 開始
    // ***********************************************************************************************************************************************
    // idで要素を取得する
    function el(id) {
        return document.getElementById(id);
    }

    // 成功と失敗を通知する
    function showNotice(message, isError) {
        const box = el('labelNotice');
        clearTimeout(noticeTimer);
        box.textContent = message;
        box.classList.toggle('is-error', Boolean(isError));
        box.hidden = false;
        if (!isError) noticeTimer = setTimeout(() => { box.hidden = true; }, 4000);
    }

    // 確認画面を表示して結果を返す
    function confirmAsk(message) {
        return new Promise((resolve) => {
            const dialog = el('confirmDialog');
            el('labelConfirmMessage').textContent = message;
            el('btnConfirmOk').onclick = () => dialog.close('ok');
            el('btnConfirmCancel').onclick = () => dialog.close('');
            dialog.addEventListener('close', () => resolve(dialog.returnValue === 'ok'), { once: true });
            dialog.returnValue = '';
            dialog.showModal();
        });
    }

    // 画面を切り替えて、必要な読み込みを行う
    function showView(viewId) {
        for (const view of document.querySelectorAll('.view')) view.hidden = view.id !== viewId;
        for (const button of document.querySelectorAll('[data-view]')) button.classList.toggle('is-active', button.dataset.view === viewId);
        if (viewLoaders[viewId]) runAction(null, viewLoaders[viewId]);
    }

    // 編集中の内容を確認してから画面を移動する
    async function navigate(viewId) {
        if (await leaveEditor()) showView(viewId);
    }

    // サーバへ要求する
    async function api(name, body, timeoutMs) {
        const headers = { 'Content-Type': 'application/json', 'X-ADM-Client': 'web' };
        const token = sessionStorage.getItem(TOKEN_KEY);
        if (token) headers['X-ADM-Token'] = token;
        let result;
        try {
            const res = await fetch(`/api/${name}`, { method: 'POST', headers, body: JSON.stringify(body || {}), signal: AbortSignal.timeout(timeoutMs || REQUEST_TIMEOUT_MS) });
            result = await res.json();
        } catch {
            el('labelStatusConnection').textContent = 'サーバ応答なし';
            throw new Error('サーバから応答がありません。保存した場合は、結果を確認してから操作してください。');
        }
        if (result.ok) return result.data;
        if (result.code === 'EXPIRED') showLogin();
        throw Object.assign(new Error(result.message), { code: result.code });
    }

    // 操作を実行し、二重実行を防いで失敗を通知する
    async function runAction(button, action) {
        if (button) button.disabled = true;
        try {
            await action();
        } catch (err) {
            console.error(err.message);
            showNotice(err.message, true);
        } finally {
            if (button) button.disabled = false;
        }
    }

    // フォームの送信に処理を登録する
    function onSubmit(formId, buttonId, action) {
        el(formId).addEventListener('submit', () => runAction(el(buttonId), action));
    }
    // ***********************************************************************************************************************************************
    // 画面の共通処理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 認証 開始
    // ***********************************************************************************************************************************************
    // ログイン状態を消してログイン画面を表示する
    function showLogin() {
        sessionStorage.removeItem(TOKEN_KEY);
        currentUser = null;
        closeEditor();
        el('mainMenu').hidden = true;
        el('labelStatusUser').textContent = '-';
        for (const form of document.querySelectorAll('form')) form.reset();
        resetOrderList();
        resetReports();
        resetAdmin();
        showView('viewLogin');
    }

    // 利用者に合わせてメニューと画面を表示する
    function enterApp(user) {
        currentUser = user;
        el('mainMenu').hidden = false;
        el('labelStatusUser').textContent = user.userName;
        el('labelStatusMaintenance').textContent = user.maintenance ? '有効' : '無効';
        for (const node of document.querySelectorAll('.admin-only')) node.hidden = user.role !== 'admin';
        for (const button of el('mainMenu').querySelectorAll('button')) {
            const isAdminOnly = button.classList.contains('admin-only');
            button.hidden = (isAdminOnly && user.role !== 'admin') || (user.mustChange && button.id !== 'btnNavPassword' && button.id !== 'btnLogout');
        }
        showView(user.mustChange ? 'viewPassword' : 'viewDashboard');
        if (user.mustChange) showNotice('仮パスワードを変更してください。');
    }

    // 初回管理者を登録する
    async function setup() {
        const password = el('inputSetupPassword').value;
        if (password !== el('inputSetupConfirm').value) throw new Error('確認用のパスワードが一致しません。');
        await api('auth/setup', { userId: el('inputSetupId').value, userName: el('inputSetupName').value, password });
        showLogin();
        showNotice('管理者を登録しました。ログインしてください。');
    }

    // ログインする
    async function login() {
        const data = await api('auth/login', { userId: el('inputLoginId').value, password: el('inputLoginPassword').value });
        sessionStorage.setItem(TOKEN_KEY, data.token);
        el('formLogin').reset();
        el('labelNotice').hidden = true;
        enterApp(data.user);
    }

    // パスワードを変更する
    async function changePassword() {
        const newPassword = el('inputNewPassword').value;
        if (newPassword !== el('inputNewConfirm').value) throw new Error('確認用のパスワードが一致しません。');
        await api('auth/password', { currentPassword: el('inputCurrentPassword').value, newPassword });
        el('formPassword').reset();
        enterApp({ ...currentUser, mustChange: false });
        showNotice('パスワードを変更しました。');
    }

    // ログアウトする
    async function logout() {
        const warning = edit && edit.dirty ? '未保存の内容は破棄されます。\n' : '';
        if (!await confirmAsk(`${warning}ログアウトしますか？`)) return;
        await api('auth/logout');
        showLogin();
        showNotice('ログアウトしました。');
    }
    // ***********************************************************************************************************************************************
    // 認証 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 受注一覧 開始
    // ***********************************************************************************************************************************************
    const searchState = { filter: null, sort: 'OrderDate', order: 'desc', page: 1, pages: 1 };

    // 一覧の条件と表示を初期状態に戻す
    function resetOrderList() {
        Object.assign(searchState, { filter: null, sort: 'OrderDate', order: 'desc', page: 1, pages: 1 });
        el('orderRows').replaceChildren();
        el('labelSearchCount').textContent = '';
        el('labelPage').textContent = '1 / 1';
    }

    // 選択欄に候補を設定する（選択中の値は残す）
    function fillSelect(id, items) {
        const select = el(id);
        const selected = select.value;
        select.replaceChildren(new Option('すべて', ''), ...items.map((item) => new Option(item.active ? item.name : `${item.name}（停止）`, String(item.id))));
        select.value = selected;
        if (select.selectedIndex < 0) select.value = '';
    }

    // 検索条件の入力値を読み取る
    function readFilter() {
        return {
            dateFrom: el('inputDateFrom').value,
            dateTo: el('inputDateTo').value,
            customerName: el('inputCustomerName').value.trim(),
            categoryId: el('selectSearchCategory').value,
            productId: el('selectSearchProduct').value,
            staffId: el('selectSearchStaff').value,
            regionId: el('selectSearchRegion').value,
            status: el('selectSearchStatus').value,
            amountMin: el('inputAmountMin').value,
            amountMax: el('inputAmountMax').value,
            includeDeleted: currentUser.role === 'admin' && el('checkDeleted').checked,
        };
    }

    // 一覧の行に置くボタンを作る
    function createRowButton(text, action) {
        const button = document.createElement('button');
        button.type = 'button';
        button.textContent = text;
        button.addEventListener('click', () => runAction(button, action));
        return button;
    }

    // 表のセルを作る
    function createCell(text, isNumber, tag) {
        const cell = document.createElement(tag || 'td');
        cell.textContent = text;
        if (isNumber) cell.className = 'number';
        return cell;
    }

    // 受注1件の表示用セルを作る
    function createOrderCells(order) {
        return [
            createCell(order.orderId, true), createCell(order.orderDate), createCell(order.customerName), createCell(order.productName), createCell(order.staffName),
            createCell(order.quantity.toLocaleString('ja-JP'), true), createCell(order.unitPrice.toLocaleString('ja-JP'), true), createCell(order.amount.toLocaleString('ja-JP'), true),
            createCell(order.isDeleted ? `${order.status}（削除済）` : order.status),
        ];
    }

    // 受注1件の行を作る
    function createOrderRow(order) {
        const row = document.createElement('tr');
        row.classList.toggle('is-deleted', order.isDeleted);
        row.append(...createOrderCells(order));
        const actionCell = document.createElement('td');
        actionCell.className = 'no-print';
        if (!order.isDeleted) actionCell.append(createRowButton('編集', () => openEditor(order.orderId)));
        else if (currentUser.role === 'admin') actionCell.append(createRowButton('復元', () => restoreOrder(order.orderId)));
        row.append(actionCell);
        return row;
    }

    // 並べ替えの向きを見出しに表示する
    function updateSortMarks() {
        for (const button of document.querySelectorAll('[data-sort]')) {
            if (button.dataset.sort === searchState.sort) button.dataset.order = searchState.order;
            else delete button.dataset.order;
        }
    }

    // 現在の条件で受注を読み込んで表示する
    async function loadOrders() {
        const data = await api('order/search', { filter: searchState.filter, sort: searchState.sort, order: searchState.order, page: searchState.page });
        searchState.page = data.page;
        searchState.pages = data.pages;
        el('orderRows').replaceChildren(...data.rows.map(createOrderRow));
        el('labelSearchCount').textContent = `${data.total.toLocaleString('ja-JP')}件`;
        el('labelPage').textContent = `${data.page} / ${data.pages}`;
        el('btnPagePrev').disabled = data.page <= 1;
        el('btnPageNext').disabled = data.page >= data.pages;
        updateSortMarks();
    }

    // 入力中の条件で1ページ目から検索する
    async function searchOrders() {
        searchState.filter = readFilter();
        searchState.page = 1;
        await loadOrders();
    }

    // 受注一覧を開いたときに候補と一覧を読み込む
    async function openOrderList() {
        const options = await api('master/options');
        fillSelect('selectSearchCategory', options.categories);
        fillSelect('selectSearchProduct', options.products);
        fillSelect('selectSearchStaff', options.staff);
        fillSelect('selectSearchRegion', options.regions);
        if (!searchState.filter) searchState.filter = readFilter();
        await loadOrders();
    }

    // 受注一覧の操作を登録する
    viewLoaders.viewOrderList = openOrderList;
    onSubmit('formSearch', 'btnSearch', searchOrders);
    // 条件欄が初期化された後に検索する
    el('btnSearchClear').addEventListener('click', () => setTimeout(() => runAction(null, searchOrders), 0));
    el('btnPagePrev').addEventListener('click', () => runAction(null, async () => { searchState.page -= 1; await loadOrders(); }));
    el('btnPageNext').addEventListener('click', () => runAction(null, async () => { searchState.page += 1; await loadOrders(); }));
    el('btnOrderPrint').addEventListener('click', () => window.print());
    for (const button of document.querySelectorAll('[data-sort]')) {
        button.addEventListener('click', () => runAction(null, async () => {
            searchState.order = searchState.sort === button.dataset.sort && searchState.order === 'asc' ? 'desc' : 'asc';
            searchState.sort = button.dataset.sort;
            searchState.page = 1;
            await loadOrders();
        }));
    }
    // ***********************************************************************************************************************************************
    // 受注一覧 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 受注入力と編集ロック 開始
    // ***********************************************************************************************************************************************
    let edit = null;
    let heartbeatTimer = 0;
    let idleTimer = 0;
    let lastInputAt = Date.now();
    let lastBeatAt = Date.now();
    let isWarned = false;
    let isOpening = false;

    // 編集ロックの定期処理を止める
    function stopTimers() {
        clearInterval(heartbeatTimer);
        clearInterval(idleTimer);
    }

    // 編集状態を終了する
    function closeEditor() {
        stopTimers();
        edit = null;
    }

    // ロックを解除する
    async function releaseLock(table, id, lockToken) {
        try {
            await api('lock/release', { table, id, lockToken });
        } catch (err) {
            console.error(err.message); // 解除に失敗しても期限切れで回復するため続行する
        }
    }

    // 未保存を確認して編集を離れる
    async function leaveEditor() {
        if (!edit) return true;
        if (edit.dirty && !await confirmAsk('未保存の内容があります。破棄して移動しますか？')) return false;
        if (!edit) return true;
        const { table, id, token } = edit;
        closeEditor();
        if (token) await releaseLock(table, id, token);
        return true;
    }

    // ロックの状態を表示する（受注以外は通知で表示する）
    function showLockInfo(message) {
        if (edit && edit.table !== ORDER_TABLE) {
            if (message) showNotice(message, true);
            return;
        }
        el('labelLockInfo').textContent = message;
        el('labelLockInfo').hidden = !message;
    }

    // ほかの利用者が編集中であることを表す文を作る
    function holderMessage(holder) {
        return `${holder.userName} さん（${holder.pcName}）が ${holder.startedAt} から編集中です。閲覧のみできます。`;
    }

    // ロックを取得し、期限切れの場合は確認して引き継ぐ
    async function acquireLock(table, id) {
        const result = await api('lock/acquire', { table, id });
        if (result.status !== 'locked' || !result.expired) return result;
        const { userId, userName, pcName, heartbeatAt } = result.holder;
        if (!await confirmAsk(`${userName} さん（${pcName}）の編集は期限切れです。引き継ぎますか？`)) return result;
        return api('lock/takeover', { table, id, holderId: userId, heartbeatAt });
    }

    // 編集中であることをサーバへ知らせる
    async function sendHeartbeat() {
        const current = edit;
        if (!current || !current.token) return;
        const active = lastInputAt > lastBeatAt;
        lastBeatAt = Date.now();
        try {
            await api('lock/heartbeat', { table: current.table, id: current.id, lockToken: current.token, active });
        } catch (err) {
            if (edit !== current) return;
            if (err.code === 'CONFLICT') {
                current.token = '';
                stopTimers();
                showLockInfo(err.message);
            }
            showNotice(err.message, true);
        }
    }

    // 無操作が続いた場合は予告してロックを解除する
    async function checkIdle() {
        const current = edit;
        if (!current || !current.token) return;
        const idle = Date.now() - lastInputAt;
        if (idle >= EDIT_IDLE_MS) {
            const lockToken = current.token;
            current.token = '';
            stopTimers();
            showLockInfo('操作がなかったため編集の権利を解除しました。入力内容は残っています。保存時にもう一度取得します。');
            await releaseLock(current.table, current.id, lockToken);
        } else if (idle >= EDIT_IDLE_MS - EDIT_WARN_MS && !isWarned) {
            isWarned = true;
            showNotice('操作がないため、まもなく編集の権利を解除します。', true);
        }
    }

    // 編集ロックの定期処理を始める
    function startTimers() {
        stopTimers();
        lastInputAt = Date.now();
        lastBeatAt = Date.now();
        isWarned = false;
        heartbeatTimer = setInterval(sendHeartbeat, HEARTBEAT_MS);
        idleTimer = setInterval(checkIdle, 5000);
    }

    // 入力欄の候補を設定する（停止中は選択中の値だけ残す）
    function fillEditSelect(id, items, currentId) {
        const options = items.filter((item) => item.active || item.id === currentId)
            .map((item) => new Option(item.active ? item.name : `${item.name}（停止）`, String(item.id)));
        el(id).replaceChildren(new Option('選択してください', ''), ...options);
        el(id).value = currentId ? String(currentId) : '';
    }

    // 金額を計算して表示する
    function updateAmount() {
        const amount = Number(el('inputQuantity').value) * Number(el('inputUnitPrice').value);
        el('labelAmount').textContent = amount.toLocaleString('ja-JP');
    }

    // 受注入力画面を表示する
    function renderEditor(options, order, readOnly) {
        el('formOrder').reset();
        fillEditSelect('selectOrderCustomer', options.customers, order.customerId);
        fillEditSelect('selectOrderProduct', options.products, order.productId);
        fillEditSelect('selectOrderStaff', options.staff, order.staffId);
        el('inputOrderDate').value = order.orderDate;
        el('inputQuantity').value = order.quantity;
        el('inputUnitPrice').value = order.unitPrice;
        el('selectOrderStatus').value = order.status;
        el('inputNote').value = order.note;
        for (const node of el('formOrder').querySelectorAll('input, select, textarea')) node.disabled = readOnly;
        el('btnOrderSave').disabled = readOnly;
        el('btnOrderDelete').disabled = readOnly;
        el('btnOrderDelete').hidden = !edit.id;
        el('labelOrderTitle').textContent = edit.id ? `受注入力（番号 ${edit.id}）` : '受注入力（新規）';
        updateAmount();
        showView('viewOrderEdit');
    }

    // 新規または既存の受注を開く
    async function openEditor(orderId) {
        if (isOpening) return;
        isOpening = true;
        try {
            const options = await api('master/options');
            if (!orderId) {
                edit = { table: ORDER_TABLE, id: 0, rowVersion: 0, token: '', dirty: false, products: options.products };
                showLockInfo('');
                renderEditor(options, { orderDate: formatDateTime(new Date()).slice(0, 10), quantity: 1, unitPrice: '', status: '受付', note: '' }, false);
                return;
            }
            const result = await acquireLock(ORDER_TABLE, orderId);
            const isMine = result.status === 'ok';
            if (result.record.isDeleted) {
                if (isMine) await releaseLock(ORDER_TABLE, orderId, result.token);
                await loadOrders();
                throw new Error('この受注は削除されています。');
            }
            edit = { table: ORDER_TABLE, id: orderId, rowVersion: result.record.rowVersion, token: isMine ? result.token : '', dirty: false, products: options.products };
            showLockInfo(isMine ? '' : holderMessage(result.holder));
            renderEditor(options, result.record, !isMine);
            if (isMine) startTimers();
        } finally {
            isOpening = false;
        }
    }

    // 解除後の保存や削除の前にロックを取り直す
    async function ensureLock(current) {
        if (current.token) return;
        const result = await acquireLock(current.table, current.id);
        if (result.status !== 'ok') throw new Error('ほかの利用者が編集中のため、実行できません。');
        if (result.record.isDeleted || result.record.rowVersion !== current.rowVersion) {
            await releaseLock(current.table, current.id, result.token);
            throw new Error('内容が更新されています。開き直してください。');
        }
        current.token = result.token;
        showLockInfo('');
        startTimers();
    }

    // 入力内容を読み取る
    function readOrderForm() {
        return {
            orderDate: el('inputOrderDate').value,
            customerId: el('selectOrderCustomer').value,
            productId: el('selectOrderProduct').value,
            staffId: el('selectOrderStaff').value,
            quantity: el('inputQuantity').value,
            unitPrice: el('inputUnitPrice').value,
            status: el('selectOrderStatus').value,
            note: el('inputNote').value,
        };
    }

    // 受注入力を終えて一覧へ戻る
    function finishEditor(message) {
        closeEditor();
        showView('viewOrderList');
        showNotice(message);
    }

    // 確認して保存する
    async function saveOrder() {
        const current = edit;
        const order = readOrderForm();
        const label = (id) => el(id).selectedOptions[0].textContent;
        const message = `次の内容で保存しますか？\n受注日：${order.orderDate}\n顧客：${label('selectOrderCustomer')}\n商品：${label('selectOrderProduct')}\n担当者：${label('selectOrderStaff')}\n金額：${el('labelAmount').textContent}円\n状態：${order.status}`;
        if (!await confirmAsk(message) || edit !== current) return;
        if (!current.id) {
            const data = await api('order/create', { order });
            finishEditor(`登録しました（番号 ${data.orderId}）。`);
            return;
        }
        await ensureLock(current);
        await api('order/update', { orderId: current.id, rowVersion: current.rowVersion, lockToken: current.token, order });
        finishEditor('保存しました。');
    }

    // 確認して削除する
    async function deleteOrder() {
        const current = edit;
        if (!await confirmAsk(`番号 ${current.id} の受注を削除しますか？\n入力中の変更は保存されません。`) || edit !== current) return;
        await ensureLock(current);
        await api('order/delete', { orderId: current.id, rowVersion: current.rowVersion, lockToken: current.token });
        finishEditor('削除しました。');
    }

    // 削除済みの受注を復元する
    async function restoreOrder(orderId) {
        const result = await acquireLock(ORDER_TABLE, orderId);
        if (result.status !== 'ok') throw new Error('ほかの利用者が操作中のため、復元できません。');
        let isDone = false;
        try {
            if (!await confirmAsk(`番号 ${orderId} の受注を復元しますか？`)) return;
            await api('order/restore', { orderId, rowVersion: result.record.rowVersion, lockToken: result.token });
            isDone = true;
        } finally {
            if (!isDone) await releaseLock(ORDER_TABLE, orderId, result.token);
        }
        await loadOrders();
        showNotice('復元しました。');
    }

    // 受注入力の操作を登録する
    onSubmit('formOrder', 'btnOrderSave', saveOrder);
    el('btnOrderNew').addEventListener('click', () => runAction(el('btnOrderNew'), () => openEditor(0)));
    el('btnOrderDelete').addEventListener('click', () => runAction(el('btnOrderDelete'), deleteOrder));
    el('btnOrderCancel').addEventListener('click', () => runAction(el('btnOrderCancel'), () => navigate('viewOrderList')));
    el('formOrder').addEventListener('input', () => {
        if (edit) edit.dirty = true;
        updateAmount();
    });
    // 商品を選んだら標準単価を表示する
    el('selectOrderProduct').addEventListener('change', () => {
        const product = edit && edit.products.find((item) => String(item.id) === el('selectOrderProduct').value);
        if (product) el('inputUnitPrice').value = product.price;
        updateAmount();
    });
    // 操作した時刻を記録する
    for (const type of ['pointerdown', 'keydown', 'input']) {
        document.addEventListener(type, () => {
            lastInputAt = Date.now();
            isWarned = false;
        });
    }
    // 未保存のまま閉じる場合は確認する
    window.addEventListener('beforeunload', (event) => {
        if (edit && edit.dirty) event.preventDefault();
    });
    // 画面を閉じる場合はロックの解除を送る
    window.addEventListener('pagehide', () => {
        if (!edit || !edit.token) return;
        fetch('/api/lock/release', {
            method: 'POST',
            keepalive: true,
            headers: { 'Content-Type': 'application/json', 'X-ADM-Client': 'web', 'X-ADM-Token': sessionStorage.getItem(TOKEN_KEY) || '' },
            body: JSON.stringify({ table: edit.table, id: edit.id, lockToken: edit.token }),
        }).catch(() => {}); // 送れなくても期限切れで回復するため無視する
        edit.token = '';
    });
    // ***********************************************************************************************************************************************
    // 受注入力と編集ロック 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // グラフ描画 開始
    // ***********************************************************************************************************************************************
    const SVG_NS = 'http://www.w3.org/2000/svg';
    const CHART_DEFAULT_WIDTH_PX = 800;
    const LEGEND_ITEM_WIDTH_PX = 170;
    const LEGEND_ROW_PX = 22;
    const DONUT_SIDE_MIN_PX = 640;
    const ANIMATE_MS = 700;
    const chartSpecs = new Map();

    // SVGの要素を作る
    function svgNode(tag, attributes, text) {
        const node = document.createElementNS(SVG_NS, tag);
        for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, value);
        if (text !== undefined) node.textContent = text;
        return node;
    }

    // 長い名前を省略する
    function shorten(text, length) {
        return text.length > length ? `${text.slice(0, length)}…` : text;
    }

    // 大きい数値を万や億で短く表示する
    function formatShort(value) {
        return value.toLocaleString('ja-JP', { notation: 'compact', maximumFractionDigits: 1 });
    }

    // 吹き出しの内容とクリックの処理を付ける
    function decorate(node, tip, onClick) {
        node.setAttribute('data-tip', tip);
        node.setAttribute('aria-label', tip);
        if (onClick) {
            node.classList.add('clickable');
            node.addEventListener('click', () => runAction(null, onClick));
        }
        return node;
    }

    // カーソルの位置に吹き出しを表示する
    function addTooltip(svg, width) {
        const group = svgNode('g', { class: 'tip', visibility: 'hidden' });
        const box = svgNode('rect', { class: 'tip-box', rx: 6, height: 28 });
        const text = svgNode('text', { class: 'tip-text' });
        group.append(box, text);
        svg.append(group);
        svg.addEventListener('pointermove', (event) => {
            const target = event.target.closest('[data-tip]');
            if (!target) {
                group.setAttribute('visibility', 'hidden');
                return;
            }
            text.textContent = target.getAttribute('data-tip');
            group.setAttribute('visibility', 'visible');
            const area = svg.getBoundingClientRect();
            const pointX = (event.clientX - area.left) * width / area.width;
            const pointY = (event.clientY - area.top) * CHART_HEIGHT_PX / area.height;
            const size = text.getComputedTextLength() + 20;
            const x = Math.max(0, Math.min(width - size, pointX - size / 2));
            const y = pointY > 44 ? pointY - 40 : pointY + 16;
            box.setAttribute('x', x);
            box.setAttribute('y', y);
            box.setAttribute('width', size);
            text.setAttribute('x', x + 10);
            text.setAttribute('y', y + 18);
        });
        svg.addEventListener('pointerleave', () => group.setAttribute('visibility', 'hidden'));
    }

    // 系列ごとのグラデーションを作って参照を返す
    function addGradient(defs, id, index, isArea, isHorizontal) {
        const gradient = svgNode('linearGradient', { id, x1: 0, y1: 0, x2: isHorizontal ? 1 : 0, y2: isHorizontal ? 0 : 1 });
        const opacity = isArea ? [0.35, 0] : isHorizontal ? [0.65, 1] : [1, 0.65];
        gradient.append(
            svgNode('stop', { offset: 0, class: `stop-${index}`, 'stop-opacity': opacity[0] }),
            svgNode('stop', { offset: 1, class: `stop-${index}`, 'stop-opacity': opacity[1] }),
        );
        defs.append(gradient);
        return `url(#${id})`;
    }

    // 目盛りの間隔と最大値を決める
    function makeScale(max) {
        const raw = Math.max(max / 4, 1);
        const base = 10 ** Math.floor(Math.log10(raw));
        const step = [1, 2, 5, 10].find((k) => k * base >= raw) * base;
        return { step, top: Math.max(step, Math.ceil(max / step) * step) };
    }

    // 凡例を描いて、使った高さを返す
    function drawLegend(svg, items, width) {
        const perRow = Math.max(1, Math.floor(width / LEGEND_ITEM_WIDTH_PX));
        items.forEach((item, i) => {
            const x = (i % perRow) * LEGEND_ITEM_WIDTH_PX;
            const y = Math.floor(i / perRow) * LEGEND_ROW_PX + 4;
            if (item.className === 'target') svg.append(svgNode('line', { x1: x, y1: y + 6, x2: x + 14, y2: y + 6, class: 'target' }));
            else svg.append(svgNode('circle', { cx: x + 6, cy: y + 6, r: 6, class: item.className }));
            svg.append(decorate(svgNode('text', { x: x + 20, y: y + 10 }, shorten(item.name, 12)), item.name));
        });
        return Math.ceil(items.length / perRow) * LEGEND_ROW_PX;
    }

    // ドーナツグラフを描く
    function drawPie(svg, spec, width) {
        const values = spec.series[0].values.map((value) => value || 0);
        const total = values.reduce((sum, value) => sum + value, 0);
        const percent = (value) => `${(value / total * 100).toFixed(1)}%`;
        const isSide = width >= DONUT_SIDE_MIN_PX;
        let top = 0;
        if (isSide) {
            const start = (CHART_HEIGHT_PX - spec.labels.length * 28) / 2;
            spec.labels.forEach((label, i) => {
                const y = start + i * 28 + 14;
                svg.append(svgNode('circle', { cx: width * 0.56, cy: y, r: 6, class: `series-${i + 1}` }));
                svg.append(decorate(svgNode('text', { x: width * 0.56 + 16, y: y + 4 }, shorten(label, 16)), label));
                svg.append(svgNode('text', { x: Math.min(width - 8, width * 0.56 + 270), y: y + 4, 'text-anchor': 'end' }, percent(values[i])));
            });
        } else {
            top = drawLegend(svg, spec.labels.map((label, i) => ({ name: label, className: `series-${i + 1}` })), width) + 8;
        }
        const radius = (CHART_HEIGHT_PX - top - 16) / 2;
        const inner = radius * 0.64;
        const cx = isSide ? width * 0.3 : width / 2;
        const cy = top + radius + 8;
        const point = (rate, r) => `${cx + r * Math.sin(rate * 2 * Math.PI)} ${cy - r * Math.cos(rate * 2 * Math.PI)}`;
        const ring = svgNode('g', { class: 'donut' });
        let done = 0;
        values.forEach((value, i) => {
            if (!value) return;
            const start = done / total;
            done += value;
            const end = Math.min(done / total, start + 0.9999);
            const large = end - start > 0.5 ? 1 : 0;
            const d = `M ${point(start, radius)} A ${radius} ${radius} 0 ${large} 1 ${point(end, radius)} L ${point(end, inner)} A ${inner} ${inner} 0 ${large} 0 ${point(start, inner)} Z`;
            const onClick = spec.canClick && spec.canClick(i, 0) ? () => spec.onClick(i, 0) : null;
            ring.append(decorate(svgNode('path', { d, class: `slice series-${i + 1}` }), `${spec.labels[i]}：${value.toLocaleString('ja-JP')}（${percent(value)}）`, onClick));
        });
        svg.append(ring);
        svg.append(svgNode('text', { x: cx, y: cy - 6, class: 'center-label', 'text-anchor': 'middle' }, '合計'));
        svg.append(decorate(svgNode('text', { x: cx, y: cy + 20, class: 'center-value', 'text-anchor': 'middle' }, formatShort(total)), total.toLocaleString('ja-JP')));
    }

    // 指定した端だけ角を丸めた棒の形を作る
    function barPath(x, y, w, h, isHorizontal, isRounded) {
        const r = isRounded ? Math.max(0, Math.min(6, isHorizontal ? h / 2 : w / 2, isHorizontal ? w : h)) : 0;
        if (isHorizontal) return `M ${x} ${y} H ${x + w - r} Q ${x + w} ${y} ${x + w} ${y + r} V ${y + h - r} Q ${x + w} ${y + h} ${x + w - r} ${y + h} H ${x} Z`;
        return `M ${x} ${y + h} V ${y + r} Q ${x} ${y} ${x + r} ${y} H ${x + w - r} Q ${x + w} ${y} ${x + w} ${y + r} V ${y + h} Z`;
    }

    // 値を上下にはみ出さない滑らかな線を作る
    function smoothPath(points) {
        if (!points.length) return '';
        const slopes = points.slice(1).map((p, i) => (p[1] - points[i][1]) / (p[0] - points[i][0]));
        const tangents = points.map((p, i) => {
            const before = slopes[i - 1] ?? slopes[i] ?? 0;
            const after = slopes[i] ?? before;
            return before * after <= 0 ? 0 : 2 * before * after / (before + after);
        });
        return points.slice(1).reduce((d, p, i) => {
            const [x, y] = points[i];
            const third = (p[0] - x) / 3;
            return `${d} C ${x + third} ${y + tangents[i] * third} ${p[0] - third} ${p[1] - tangents[i + 1] * third} ${p[0]} ${p[1]}`;
        }, `M ${points[0][0]} ${points[0][1]}`);
    }

    // 棒、横棒、折れ線、積み上げ棒を描く
    function drawAxisChart(svg, spec, width, id) {
        const isHorizontal = spec.type === 'hbar';
        const isStack = spec.type === 'stack';
        const isLine = spec.type === 'line';
        const count = spec.labels.length;
        const legend = spec.series.length > 1 || spec.target ? spec.series.map((item, j) => ({ name: item.name, className: `series-${j + 1}` })) : [];
        if (spec.target) legend.push({ name: '目標', className: 'target' });
        const top = drawLegend(svg, legend, width) + 12;
        const left = isHorizontal ? 130 : 64;
        const plotWidth = width - left - 32;
        const plotHeight = CHART_HEIGHT_PX - top - 28;
        const bottom = top + plotHeight;
        const totals = spec.labels.map((label, i) => spec.series.reduce((sum, item) => sum + (item.values[i] || 0), 0));
        const peaks = isStack ? totals : spec.series.flatMap((item) => item.values.map((value) => value || 0));
        const scale = makeScale(Math.max(0, ...peaks, ...(spec.target || []).map((value) => value || 0)));
        const length = (value) => value / scale.top * (isHorizontal ? plotWidth : plotHeight);
        const band = (isHorizontal ? plotHeight : plotWidth) / count;
        const defs = svgNode('defs', {});
        svg.append(defs);

        // 目盛り線と目盛りの値を描く
        for (let value = 0; value <= scale.top; value += scale.step) {
            if (isHorizontal) {
                const x = left + length(value);
                svg.append(svgNode('line', { x1: x, y1: top, x2: x, y2: bottom, class: 'axis' }));
                svg.append(svgNode('text', { x, y: bottom + 18, class: 'tick', 'text-anchor': 'middle' }, formatShort(value)));
            } else {
                const y = bottom - length(value);
                svg.append(svgNode('line', { x1: left, y1: y, x2: left + plotWidth, y2: y, class: 'axis' }));
                svg.append(svgNode('text', { x: left - 8, y: y + 4, class: 'tick', 'text-anchor': 'end' }, formatShort(value)));
            }
        }

        // 項目名を重ならない間隔で描く
        const skip = Math.max(1, Math.ceil((isHorizontal ? 14 : 70) / band));
        spec.labels.forEach((label, i) => {
            if (i % skip !== 0) return;
            const attributes = isHorizontal
                ? { x: left - 8, y: top + band * (i + 0.5) + 4, class: 'tick', 'text-anchor': 'end' }
                : { x: left + band * (i + 0.5), y: bottom + 18, class: 'tick', 'text-anchor': 'middle' };
            svg.append(decorate(svgNode('text', attributes, shorten(label, 8)), label));
        });

        // 値を描く
        const stacked = spec.labels.map(() => 0);
        const lastIndex = spec.labels.map((label, i) => spec.series.reduce((last, item, j) => (item.values[i] ? j : last), -1));
        const plot = svgNode('g', { class: isLine ? 'plot-line' : isHorizontal ? 'plot-h' : 'plot' });
        spec.series.forEach((item, j) => {
            const index = j + 1;
            const fill = isLine ? '' : addGradient(defs, `grad-${id}-${index}`, index, false, isHorizontal);
            const points = [];
            const marks = [];
            item.values.forEach((value, i) => {
                if (value === null) return;
                const tip = `${spec.labels[i]} ${item.name}：${value.toLocaleString('ja-JP')}`;
                const onClick = spec.canClick && spec.canClick(i, j) ? () => spec.onClick(i, j) : null;
                if (isLine) {
                    const x = left + band * (i + 0.5);
                    const y = bottom - length(value);
                    points.push([x, y]);
                    marks.push(decorate(svgNode('circle', { cx: x, cy: y, r: 5, class: `dot series-${index}` }), tip, onClick));
                    return;
                }
                const slots = isStack ? 1 : spec.series.length;
                const size = Math.max(1, Math.min(48, band * 0.72 / slots));
                const offset = band * (i + 0.5) - size * slots / 2 + (isStack ? 0 : size * j);
                const isRounded = !isStack || lastIndex[i] === j;
                const d = isHorizontal
                    ? barPath(left, top + offset, length(value), size, true, isRounded)
                    : barPath(left + offset, bottom - length(value) - (isStack ? length(stacked[i]) : 0), size, length(value), false, isRounded);
                marks.push(decorate(svgNode('path', { d, fill, class: 'bar' }), tip, onClick));
                stacked[i] += value;
            });
            if (isLine && points.length) {
                const d = smoothPath(points);
                if (spec.series.length === 1) {
                    const area = addGradient(defs, `area-${id}-${index}`, index, true, false);
                    plot.append(svgNode('path', { d: `${d} L ${points[points.length - 1][0]} ${bottom} L ${points[0][0]} ${bottom} Z`, fill: area, class: 'area' }));
                }
                plot.append(svgNode('path', { d, pathLength: 1, class: `line series-${index}` }));
            }
            plot.append(...marks);
        });
        svg.append(plot);

        // 目標の線と点を描く
        if (spec.target) {
            const points = [];
            const marks = [];
            spec.target.forEach((value, i) => {
                if (value === null) return;
                const x = left + band * (i + 0.5);
                const y = bottom - length(value);
                points.push(`${x},${y}`);
                marks.push(decorate(svgNode('circle', { cx: x, cy: y, r: 4, class: 'target-dot' }), `${spec.labels[i]} 目標：${value.toLocaleString('ja-JP')}`));
            });
            svg.append(svgNode('polyline', { points: points.join(' '), class: 'target' }), ...marks);
        }
    }

    // 保持している内容でグラフを描く
    function renderChart(id) {
        const box = el(id);
        const item = chartSpecs.get(id);
        const { spec } = item;
        box.replaceChildren();
        item.width = box.clientWidth;
        const hasValue = spec.series.some((series) => series.values.some((value) => value));
        if (!spec.labels.length || !hasValue) {
            box.textContent = '該当するデータがありません。';
            return;
        }
        const width = item.width || CHART_DEFAULT_WIDTH_PX;
        const isFresh = Date.now() - item.drawnAt < ANIMATE_MS;
        const svg = svgNode('svg', { viewBox: `0 0 ${width} ${CHART_HEIGHT_PX}`, class: isFresh ? 'animate' : 'still' });
        box.append(svg);
        if (spec.type === 'pie') drawPie(svg, spec, width);
        else drawAxisChart(svg, spec, width, id);
        addTooltip(svg, width);
    }

    // グラフの内容を保持して表示する
    function drawChart(id, spec) {
        chartSpecs.set(id, { spec, width: 0, drawnAt: Date.now() });
        renderChart(id);
    }

    // 幅が変わったグラフは、DBを読まずに描き直す
    const chartObserver = new ResizeObserver((entries) => {
        requestAnimationFrame(() => {
            for (const { target } of entries) {
                const item = chartSpecs.get(target.id);
                if (item && target.clientWidth && target.clientWidth !== item.width) renderChart(target.id);
            }
        });
    });
    for (const id of ['chartMonthly', 'chartCategory', 'chartSummary']) chartObserver.observe(el(id));
    // ***********************************************************************************************************************************************
    // グラフ描画 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // ダッシュボードと集計 開始
    // ***********************************************************************************************************************************************
    const VALUE_NAMES = { amount: '金額合計', quantity: '数量合計', count: '件数', average: '平均金額' };
    const SUMMARY_PRINT_WIDTH_PX = 1040; // A4横の印刷できる幅
    const SUMMARY_PRINT_COLUMN_PX = 80; // 印刷時の1列の最小幅
    let summary = null;
    let isPrinting = false;

    // 集計と数値カードの表示を消す
    function resetReports() {
        chartSpecs.clear();
        summary = null;
        for (const id of ['labelSales', 'labelCount', 'labelAchievement', 'labelYearRatio']) el(id).textContent = '-';
        for (const id of ['chartMonthly', 'chartCategory', 'chartSummary', 'summaryTable', 'detailRows']) el(id).replaceChildren();
        el('detailArea').hidden = true;
    }

    // 割合を表示用にする（分母がなければ「-」）
    function formatRatio(value, base) {
        return base ? `${(value / base * 100).toFixed(1)}%` : '-';
    }

    // ダッシュボードを読み込んで表示する
    async function loadDashboard() {
        const data = await api('dashboard');
        el('labelSales').textContent = `${data.sales.toLocaleString('ja-JP')}円`;
        el('labelCount').textContent = `${data.count.toLocaleString('ja-JP')}件`;
        el('labelAchievement').textContent = formatRatio(data.sales, data.target);
        el('labelYearRatio').textContent = formatRatio(data.sales, data.lastYearSales);
        drawChart('chartMonthly', {
            type: 'bar',
            labels: data.monthly.map((item) => item.month),
            series: [{ name: '売上', values: data.monthly.map((item) => item.sales) }],
            target: data.monthly.map((item) => item.target),
        });
        const categories = groupTop(data.categories.map((item) => ({ ...item, keys: [item.key] })), (item) => (item.keys.length > 1
            ? data.categories.filter((row) => item.keys.includes(row.key)).reduce((sum, row) => sum + row.amount, 0)
            : data.categories.find((row) => row.key === item.keys[0]).amount));
        drawChart('chartCategory', {
            type: 'pie',
            labels: categories.map((item) => item.label),
            series: [{ name: '金額', values: categories.map((item) => data.categories.filter((row) => item.keys.includes(row.key)).reduce((sum, row) => sum + row.amount, 0)) }],
        });
    }

    // 項目が多い場合は上位と「その他」にまとめる
    function groupTop(items, valueOf) {
        if (items.length <= CHART_MAX_SERIES) return items;
        const sorted = [...items].sort((a, b) => valueOf(b) - valueOf(a));
        const rest = sorted.slice(CHART_MAX_SERIES - 1);
        return [...sorted.slice(0, CHART_MAX_SERIES - 1), { key: null, label: 'その他', keys: rest.flatMap((item) => item.keys) }];
    }

    // 指定した組み合わせの値を計算する
    function measure(mainKeys, subKeys) {
        const total = { amount: 0, quantity: 0, count: 0 };
        for (const main of mainKeys) {
            for (const sub of subKeys) {
                const cell = summary.cells.get(`${main}\t${sub}`);
                if (!cell) continue;
                total.amount += cell.amount;
                total.quantity += cell.quantity;
                total.count += cell.count;
            }
        }
        const type = el('selectValue').value;
        if (!total.count) return null;
        return type === 'average' ? Math.round(total.amount / total.count) : total[type];
    }

    // 集計表を作る
    function buildSummaryRows() {
        const { mains, subs, query, mainName } = summary;
        const subKeys = subs.length ? subs.map((item) => item.key) : [''];
        const mainKeys = mains.map((item) => item.key);
        const valueName = VALUE_NAMES[el('selectValue').value];
        const head = query.axisSub ? [mainName, ...subs.map((item) => item.label), '合計'] : [mainName, valueName];
        const line = (label, keys) => [label, ...(query.axisSub ? subs.map((item) => measure(keys, [item.key])) : []), measure(keys, subKeys)];
        return [head, ...mains.map((item) => line(item.label, [item.key])), line('合計', mainKeys)];
    }

    // 集計表の見出し行を作る
    function toSummaryHead(texts) {
        const row = document.createElement('tr');
        row.append(...texts.map((text) => createCell(text, false, 'th')));
        return row;
    }

    // 集計表の値の行を作る
    function toSummaryRow(label, values) {
        const row = document.createElement('tr');
        row.append(createCell(label), ...values.map((value) => createCell(value === null ? '-' : value.toLocaleString('ja-JP'), true)));
        return row;
    }

    // 画面用に、全列を1つの表にする
    function buildScreenTable(head, body) {
        const thead = document.createElement('thead');
        thead.append(toSummaryHead(head));
        const tbody = document.createElement('tbody');
        tbody.append(...body.map(([label, ...values]) => toSummaryRow(label, values)));
        return [thead, tbody];
    }

    // 印刷用に、用紙幅に入る列数ごとに段を分ける
    function buildPrintBlocks(head, body) {
        const valueCount = head.length - 1;
        const per = Math.min(valueCount, Math.floor(SUMMARY_PRINT_WIDTH_PX / SUMMARY_PRINT_COLUMN_PX) - 1);
        const blocks = [];
        for (let start = 1; start <= valueCount; start += per) {
            const block = document.createElement('tbody');
            // 2段目以降は間を空ける
            if (start > 1) {
                const gap = document.createElement('tr');
                gap.className = 'gap';
                const cell = createCell('');
                cell.colSpan = per + 1;
                gap.append(cell);
                block.append(gap);
            }
            block.append(toSummaryHead([head[0], ...head.slice(start, start + per)]));
            block.append(...body.map((line) => toSummaryRow(line[0], line.slice(start, start + per))));
            blocks.push(block);
        }
        return blocks;
    }

    // 集計表を表示する
    function renderSummaryTable() {
        const [head, ...body] = buildSummaryRows();
        el('summaryTable').replaceChildren(...(isPrinting ? buildPrintBlocks(head, body) : buildScreenTable(head, body)));
    }

    // 印刷の前後で、DBを読まずに表の形を切り替える
    function switchSummaryLayout(forPrint) {
        isPrinting = forPrint;
        if (summary) renderSummaryTable();
    }
    window.addEventListener('beforeprint', () => switchSummaryLayout(true));
    window.addEventListener('afterprint', () => switchSummaryLayout(false));

    // 集計グラフを表示する
    function renderSummaryChart() {
        const type = el('selectChartType').value;
        const value = el('selectValue').value;
        const { query } = summary;
        if (value === 'average' && (type === 'pie' || type === 'stack')) {
            chartSpecs.delete('chartSummary');
            el('chartSummary').textContent = '円グラフと積み上げ棒は、金額合計・数量合計・件数で使います。';
            return;
        }
        const allSubKeys = summary.subs.length ? summary.subs.map((item) => item.key) : [''];
        let mains = summary.mains.map((item) => ({ ...item, keys: [item.key] }));
        let subs = summary.subs.length ? summary.subs.map((item) => ({ ...item, keys: [item.key] })) : [{ key: '', label: VALUE_NAMES[value], keys: [''] }];
        const isTime = query.axisMain === 'month' || query.axisMain === 'year';
        if (!isTime || type === 'pie') mains = groupTop(mains, (item) => measure(item.keys, allSubKeys));
        const allMainKeys = summary.mains.map((item) => item.key);
        subs = groupTop(subs, (item) => measure(allMainKeys, item.keys));
        const isPie = type === 'pie';
        const canTarget = query.axisMain === 'month' && !query.axisSub && value === 'amount' && (type === 'bar' || type === 'line');
        drawChart('chartSummary', {
            type,
            labels: mains.map((item) => item.label),
            series: isPie
                ? [{ name: VALUE_NAMES[value], values: mains.map((item) => measure(item.keys, allSubKeys)) }]
                : subs.map((sub) => ({ name: sub.label, values: mains.map((main) => measure(main.keys, sub.keys)) })),
            target: el('checkTarget').checked && canTarget ? mains.map((item) => summary.targets[item.key] ?? null) : null,
            canClick: (i, j) => mains[i].key !== null && (isPie || subs[j].key !== null),
            onClick: (i, j) => showDetail(mains[i], isPie || !query.axisSub ? null : subs[j]),
        });
        if (el('checkTarget').checked && !canTarget) showNotice('目標は、軸1が月、軸2なし、金額合計、棒か折れ線の場合に重ねて表示します。', true);
    }

    // 表とグラフを表示し直す
    function renderSummary() {
        if (!summary) return;
        el('detailArea').hidden = true;
        renderSummaryTable();
        renderSummaryChart();
    }

    // 入力中の条件で集計する
    async function runSummary() {
        const query = { dateFrom: el('inputSummaryFrom').value, dateTo: el('inputSummaryTo').value, axisMain: el('selectAxisMain').value, axisSub: el('selectAxisSub').value };
        const mainName = el('selectAxisMain').selectedOptions[0].textContent;
        const data = await api('summary', query);
        const cells = new Map(data.cells.map((cell) => [`${cell.main}\t${cell.sub}`, cell]));
        summary = { query, mainName, mains: data.mains, subs: data.subs, targets: data.targets, cells };
        renderSummary();
    }

    // グラフで選んだ部分の明細を表示する
    async function showDetail(main, sub) {
        const { query } = summary;
        const data = await api('summary/detail', { ...query, mainKey: main.key, axisSub: sub ? query.axisSub : '', subKey: sub ? sub.key : '' });
        el('detailRows').replaceChildren(...data.rows.map((order) => {
            const row = document.createElement('tr');
            row.append(...createOrderCells(order));
            return row;
        }));
        el('labelDetailTitle').textContent = `明細：${main.label}${sub ? ` ／ ${sub.label}` : ''}（${data.rows.length.toLocaleString('ja-JP')}件）`;
        el('detailArea').hidden = false;
        el('detailArea').scrollIntoView({ behavior: 'smooth' });
    }
    // ***********************************************************************************************************************************************
    // ダッシュボードと集計 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // CSV出力と印刷 開始
    // ***********************************************************************************************************************************************
    // CSVの1項目を作る（数式として実行されないようにする）
    function csvField(value) {
        if (value === null) return '';
        if (typeof value === 'number') return String(value);
        const safe = /^[=+\-@\t\r\n]/.test(value) ? `'${value}` : value;
        return `"${safe.replace(/"/g, '""')}"`;
    }

    // BOM付き、CRLFのCSVを保存する
    function downloadCsv(name, rows) {
        const text = `\uFEFF${rows.map((row) => row.map(csvField).join(',')).join('\r\n')}\r\n`;
        const url = URL.createObjectURL(new Blob([text], { type: 'text/csv;charset=utf-8' }));
        const link = document.createElement('a');
        link.href = url;
        link.download = `ADM_${name}_${formatDateTime(new Date()).replace(/[-:]/g, '').replace(' ', '_')}.csv`;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    // 検索結果の全件をCSVにする
    async function exportOrders() {
        if (!searchState.filter) throw new Error('一覧の読み込み後に実行してください。');
        const data = await api('order/search', { filter: searchState.filter, sort: searchState.sort, order: searchState.order, page: 1, all: true });
        const head = ['番号', '受注日', '顧客', '商品', '担当者', '数量', '単価', '金額', '状態', '削除済'];
        const rows = data.rows.map((o) => [o.orderId, o.orderDate, o.customerName, o.productName, o.staffName, o.quantity, o.unitPrice, o.amount, o.status, o.isDeleted ? '削除済' : '']);
        downloadCsv('orders', [head, ...rows]);
    }

    // 集計表をCSVにする
    async function exportSummary() {
        if (!summary) throw new Error('集計してから実行してください。');
        downloadCsv('summary', buildSummaryRows());
    }

    // ダッシュボードと集計の操作を登録する
    viewLoaders.viewDashboard = loadDashboard;
    viewLoaders.viewSummary = runSummary;
    onSubmit('formSummary', 'btnSummary', runSummary);
    for (const id of ['selectValue', 'selectChartType', 'checkTarget']) el(id).addEventListener('change', () => runAction(null, async () => renderSummary()));
    el('btnOrderCsv').addEventListener('click', () => runAction(el('btnOrderCsv'), exportOrders));
    el('btnSummaryCsv').addEventListener('click', () => runAction(el('btnSummaryCsv'), exportSummary));
    el('btnSummaryPrint').addEventListener('click', () => window.print());
    // ***********************************************************************************************************************************************
    // CSV出力と印刷 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // マスタ管理と利用者管理 開始
    // ***********************************************************************************************************************************************
    const masterState = { type: 'M_Product', refs: {} };

    // 入力欄を閉じる
    function closeAdminForms() {
        el('formMaster').hidden = true;
        el('formUser').hidden = true;
        el('labelNotice').hidden = true;
    }

    // 管理画面を初期状態に戻す
    function resetAdmin() {
        masterState.type = 'M_Product';
        masterState.refs = {};
        el('selectMasterType').value = masterState.type;
        for (const id of ['masterFields', 'masterTable', 'userRows']) el(id).replaceChildren();
        closeAdminForms();
    }

    // 編集ボタン付きの行を作る
    function createAdminRow(cells, isActive, action) {
        const row = document.createElement('tr');
        row.classList.toggle('is-deleted', !isActive);
        const actionCell = document.createElement('td');
        actionCell.append(createRowButton('編集', action));
        row.append(...cells, actionCell);
        return row;
    }

    // マスタの入力欄のidを作る
    function masterFieldId(field) {
        const prefix = field.type === 'ref' ? 'select' : 'input';
        return `${prefix}Master${field.key[0].toUpperCase()}${field.key.slice(1)}`;
    }

    // マスタの表に表示する文字を作る
    function masterText(field, value) {
        if (field.type === 'int') return value.toLocaleString('ja-JP');
        if (field.type !== 'ref') return value;
        const found = masterState.refs[field.ref].find((item) => item.id === value);
        return found ? found.name : '';
    }

    // マスタの一覧を表示する
    function renderMasterTable(rows) {
        const { fields } = MASTERS[masterState.type];
        const thead = document.createElement('thead');
        const headRow = document.createElement('tr');
        headRow.append(...['番号', ...fields.map((field) => field.label), '使用状態', '操作'].map((text) => createCell(text, false, 'th')));
        thead.append(headRow);
        const tbody = document.createElement('tbody');
        tbody.append(...rows.map((record) => createAdminRow([
            createCell(record.id, true),
            ...fields.map((field) => createCell(masterText(field, record.values[field.key]), field.type === 'int')),
            createCell(record.active ? '使用中' : '使用停止'),
        ], record.active, () => openMaster(record.id))));
        el('masterTable').replaceChildren(thead, tbody);
    }

    // 選んだマスタを読み込む
    async function loadMaster() {
        const { type } = masterState;
        const data = await api('master/list', { type });
        if (type !== masterState.type) return;
        masterState.refs = data.refs;
        renderMasterTable(data.rows);
    }

    // マスタの入力欄を1つ作る
    function createMasterField(field, value) {
        const box = document.createElement('div');
        box.className = 'field';
        const label = document.createElement('label');
        const input = document.createElement(field.type === 'ref' ? 'select' : 'input');
        input.id = masterFieldId(field);
        input.required = true;
        if (field.type === 'ref') {
            const items = masterState.refs[field.ref].filter((item) => item.active || item.id === value);
            input.append(new Option('選択してください', ''), ...items.map((item) => new Option(item.active ? item.name : `${item.name}（停止）`, String(item.id))));
        } else if (field.type === 'int') {
            Object.assign(input, { type: 'number', min: field.min, max: field.max, step: 1 });
        } else if (field.type === 'month') {
            input.type = 'month';
        } else {
            Object.assign(input, { type: 'text', maxLength: NAME_MAX_LENGTH });
        }
        input.value = value ?? '';
        label.htmlFor = input.id;
        label.textContent = field.label;
        box.append(label, input);
        return box;
    }

    // マスタの入力欄を表示する
    function renderMasterForm(record, readOnly) {
        el('masterFields').replaceChildren(...MASTERS[masterState.type].fields.map((field) => createMasterField(field, record.values[field.key])));
        el('checkMasterActive').checked = record.active;
        for (const node of el('formMaster').querySelectorAll('input, select')) node.disabled = readOnly;
        el('btnMasterSave').disabled = readOnly;
        el('formMaster').hidden = false;
    }

    // 新規または既存のマスタを開く
    async function openMaster(id) {
        if (isOpening) return;
        isOpening = true;
        try {
            if (!await leaveEditor()) return;
            closeAdminForms();
            const table = masterState.type;
            await loadMaster();
            if (!id) {
                edit = { table, id: 0, rowVersion: 0, token: '', dirty: false };
                renderMasterForm({ active: true, values: {} }, false);
                return;
            }
            const result = await acquireLock(table, id);
            const isMine = result.status === 'ok';
            edit = { table, id, rowVersion: result.record.rowVersion, token: isMine ? result.token : '', dirty: false };
            renderMasterForm(result.record, !isMine);
            if (isMine) startTimers();
            else showLockInfo(holderMessage(result.holder));
        } finally {
            isOpening = false;
        }
    }

    // マスタを保存する
    async function saveMaster() {
        const current = edit;
        const values = Object.fromEntries(MASTERS[current.table].fields.map((field) => [field.key, el(masterFieldId(field)).value]));
        const active = el('checkMasterActive').checked;
        if (current.id) await ensureLock(current);
        if (edit !== current) return;
        await api('master/save', { type: current.table, id: current.id, rowVersion: current.rowVersion, lockToken: current.token, values, active });
        closeEditor();
        closeAdminForms();
        await loadMaster();
        showNotice('保存しました。');
    }

    // 利用者の一覧を読み込む
    async function loadUsers() {
        const data = await api('user/list');
        el('userRows').replaceChildren(...data.rows.map((user) => createAdminRow([
            createCell(user.userId), createCell(user.userName), createCell(USER_ROLES[user.role]), createCell(user.active ? '利用中' : '利用停止'),
        ], user.active, () => openUser(user.userId))));
    }

    // 利用者の入力欄を表示する
    function renderUserForm(user, isNew, readOnly) {
        el('formUser').reset();
        el('inputUserId').value = user.userId;
        el('inputUserName').value = user.userName;
        el('selectUserRole').value = user.role;
        el('checkUserActive').checked = user.active;
        for (const node of el('formUser').querySelectorAll('input, select')) node.disabled = readOnly;
        el('inputUserId').disabled = readOnly || !isNew;
        el('btnUserSave').disabled = readOnly;
        el('btnUserReissue').disabled = readOnly;
        // 本人のパスワードはパスワード変更画面で変える
        el('btnUserReissue').hidden = isNew || user.userId === currentUser.userId;
        el('formUser').hidden = false;
    }

    // 新規または既存の利用者を開く
    async function openUser(userId) {
        if (isOpening) return;
        isOpening = true;
        try {
            if (!await leaveEditor()) return;
            closeAdminForms();
            if (!userId) {
                edit = { table: USER_TABLE, id: '', rowVersion: 0, token: '', dirty: false };
                renderUserForm({ userId: '', userName: '', role: 'user', active: true }, true, false);
                return;
            }
            const result = await acquireLock(USER_TABLE, userId);
            const isMine = result.status === 'ok';
            edit = { table: USER_TABLE, id: userId, rowVersion: result.record.rowVersion, token: isMine ? result.token : '', dirty: false };
            renderUserForm(result.record, false, !isMine);
            if (isMine) startTimers();
            else showLockInfo(holderMessage(result.holder));
        } finally {
            isOpening = false;
        }
    }

    // 利用者を保存する
    async function saveUser() {
        const current = edit;
        const isNew = !current.id;
        const password = el('inputTempPassword').value;
        if (isNew && password.length < PASSWORD_MIN_LENGTH) throw new Error(`仮パスワードを${PASSWORD_MIN_LENGTH}文字以上で入力してください。`);
        if (!isNew && password) throw new Error('パスワードを変える場合は「パスワード再発行」を押してください。');
        const user = {
            userId: isNew ? el('inputUserId').value : current.id,
            userName: el('inputUserName').value.trim(),
            role: el('selectUserRole').value,
            active: el('checkUserActive').checked,
        };
        if (!isNew) await ensureLock(current);
        if (edit !== current) return;
        await api('user/save', { ...user, isNew, password, rowVersion: current.rowVersion, lockToken: current.token });
        closeEditor();
        closeAdminForms();
        // 本人を変更した場合は権限と表示名を反映する
        if (user.userId === currentUser.userId) {
            const me = await api('auth/me');
            if (me.role !== 'admin') {
                enterApp(me);
                return;
            }
            currentUser = me;
            el('labelStatusUser').textContent = me.userName;
        }
        await loadUsers();
        showNotice(isNew ? '追加しました。仮パスワードを本人に伝えてください。' : '保存しました。');
    }

    // 仮パスワードを再発行する
    async function reissueUser() {
        const current = edit;
        const password = el('inputTempPassword').value;
        if (password.length < PASSWORD_MIN_LENGTH) throw new Error(`仮パスワードを${PASSWORD_MIN_LENGTH}文字以上で入力してください。`);
        if (!await confirmAsk(`${current.id} のパスワードを再発行しますか？\n表示名などの変更は保存されません。`) || edit !== current) return;
        await ensureLock(current);
        await api('user/reissue', { userId: current.id, password, rowVersion: current.rowVersion, lockToken: current.token });
        closeEditor();
        closeAdminForms();
        await loadUsers();
        showNotice('再発行しました。仮パスワードを本人に伝えてください。');
    }

    // 管理画面の操作を登録する
    viewLoaders.viewMaster = async () => { closeAdminForms(); await loadMaster(); };
    viewLoaders.viewUser = async () => { closeAdminForms(); await loadUsers(); };
    onSubmit('formMaster', 'btnMasterSave', saveMaster);
    onSubmit('formUser', 'btnUserSave', saveUser);
    el('btnMasterNew').addEventListener('click', () => runAction(el('btnMasterNew'), () => openMaster(0)));
    el('btnUserNew').addEventListener('click', () => runAction(el('btnUserNew'), () => openUser('')));
    el('btnUserReissue').addEventListener('click', () => runAction(el('btnUserReissue'), reissueUser));
    for (const id of ['btnMasterCancel', 'btnUserCancel']) {
        el(id).addEventListener('click', () => runAction(el(id), async () => {
            if (await leaveEditor()) closeAdminForms();
        }));
    }
    for (const id of ['formMaster', 'formUser']) {
        el(id).addEventListener('input', () => {
            if (edit) edit.dirty = true;
        });
    }
    // 対象を切り替える前に未保存を確認する
    el('selectMasterType').addEventListener('change', () => runAction(null, async () => {
        const next = el('selectMasterType').value;
        el('selectMasterType').value = masterState.type;
        if (!await leaveEditor()) return;
        masterState.type = next;
        el('selectMasterType').value = next;
        closeAdminForms();
        await loadMaster();
    }));
    // ***********************************************************************************************************************************************
    // マスタ管理と利用者管理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // システム管理 開始
    // ***********************************************************************************************************************************************
    const SYSTEM_BUTTONS = ['btnMaintenanceOn', 'btnMaintenanceOff', 'btnBackup', 'btnInitialize'];

    // システム管理の状態を読み込んで表示する
    async function loadSystem() {
        currentUser = await api('auth/me');
        const isOn = currentUser.maintenance;
        el('labelMaintenance').textContent = isOn ? '保守モード中です。受注やマスタは保存できません。' : '通常運用中です。';
        el('labelStatusMaintenance').textContent = isOn ? '有効' : '無効';
        el('btnMaintenanceOn').disabled = isOn;
        for (const id of SYSTEM_BUTTONS.slice(1)) el(id).disabled = !isOn;
    }

    // 操作中は全ボタンを止め、終了後に状態を読み直す
    function runSystemAction(action) {
        return runAction(null, async () => {
            for (const id of SYSTEM_BUTTONS) el(id).disabled = true;
            try {
                await action();
            } finally {
                await loadSystem();
            }
        });
    }

    // 保守モードを切り替える
    async function setMaintenance(enabled) {
        if (!await confirmAsk(enabled ? '保守モードを開始しますか？\nほかの利用者は保存できなくなります。' : '保守モードを解除しますか？')) return;
        await api('system/maintenance', { enabled });
        showNotice(enabled ? '保守モードを開始しました。' : '保守モードを解除しました。');
    }

    // バックアップを作成する
    async function backupData() {
        const data = await api('system/backup', {}, INIT_TIMEOUT_MS);
        showNotice(`バックアップしました（${data.name}）。`);
    }

    // 確認してデモデータを作り直す
    async function initializeData() {
        if (!await confirmAsk('受注とマスタをすべて削除し、デモデータを作り直しますか？\n利用者は残ります。実行前にバックアップします。')) return;
        el('labelMaintenance').textContent = '初期化しています。画面を閉じずにお待ちください。';
        const data = await api('system/initialize', {}, INIT_TIMEOUT_MS);
        el('formSearch').reset();
        resetOrderList();
        resetReports();
        showNotice(`初期化しました（受注 ${data.count.toLocaleString('ja-JP')}件）。`);
    }

    // システム管理の操作を登録する
    viewLoaders.viewSystem = loadSystem;
    el('btnMaintenanceOn').addEventListener('click', () => runSystemAction(() => setMaintenance(true)));
    el('btnMaintenanceOff').addEventListener('click', () => runSystemAction(() => setMaintenance(false)));
    el('btnBackup').addEventListener('click', () => runSystemAction(backupData));
    el('btnInitialize').addEventListener('click', () => runSystemAction(initializeData));
    // ***********************************************************************************************************************************************
    // システム管理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 画面の起動 開始
    // ***********************************************************************************************************************************************
    // 画面の再読み込みを防ぐ
    document.addEventListener('submit', (event) => event.preventDefault());
    onSubmit('formSetup', 'btnSetup', setup);
    onSubmit('formLogin', 'btnLogin', login);
    onSubmit('formPassword', 'btnPassword', changePassword);
    el('btnLogout').addEventListener('click', () => runAction(el('btnLogout'), logout));
    for (const button of document.querySelectorAll('[data-view]')) button.addEventListener('click', () => runAction(null, () => navigate(button.dataset.view)));

    // 状態を確認して最初の画面を表示する
    runAction(null, async () => {
        const status = await api('auth/status');
        el('labelStatusVersion').textContent = status.version;
        el('labelStatusConnection').textContent = status.connected ? (status.mode === 'local' ? '単独デモ' : '共有DB') : '未接続';
        el('labelStatusMaintenance').textContent = status.maintenance ? '有効' : '無効';
        if (!status.connected) throw new Error(status.message);
        if (status.setupRequired) {
            showView('viewSetup');
            return;
        }
        if (!sessionStorage.getItem(TOKEN_KEY)) {
            showLogin();
            return;
        }
        enterApp(await api('auth/me'));
    });
    // ***********************************************************************************************************************************************
    // 画面の起動 終了
    // ***********************************************************************************************************************************************
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 画面の処理 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// サーバの処理 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
function runServer(mode) {
    // ***********************************************************************************************************************************************
    // モジュール・定数・変数 開始
    // ***********************************************************************************************************************************************
    const http = require('node:http');
    const fs = require('node:fs');
    const os = require('node:os');
    const path = require('node:path');
    const crypto = require('node:crypto');
    const { promisify } = require('node:util');
    const odbc = psOdbc();
    const scrypt = promisify(crypto.scrypt);
    const paths = getPaths(mode);
    const HOST_HEADER = `${HOST}:${PORT}`;
    const ORIGIN = `http://${HOST_HEADER}`;
    const PC_NAME = os.hostname().slice(0, 64);
    const STATIC_FILES = {
        '/': [`${APP_NAME}.html`, 'text/html'],
        [`/${APP_NAME}.html`]: [`${APP_NAME}.html`, 'text/html'],
        [`/${APP_NAME}.css`]: [`${APP_NAME}.css`, 'text/css'],
        [`/${APP_NAME}.js`]: [`${APP_NAME}.js`, 'text/javascript'],
    };
    const sessions = new Map();
    let dbQueue = Promise.resolve();
    // ***********************************************************************************************************************************************
    // モジュール・定数・変数 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // エラーとDB操作 開始
    // ***********************************************************************************************************************************************
    // 利用者に返すエラーを作る
    function appError(code, message) {
        return Object.assign(new Error(message), { appCode: code });
    }

    // DB処理を1件ずつ順に実行する
    function enqueue(task) {
        const result = dbQueue.then(task);
        dbQueue = result.catch(() => {}); // 失敗しても後続を実行するため無視する
        return result;
    }

    // DBへ接続する
    async function openDb() {
        if (!fs.existsSync(paths.dbPath)) throw appError('DB_UNAVAILABLE', 'DBに接続できません。共有ディスクの接続とDBの場所を確認してください。');
        try {
            return await odbc.connect(connectionString(paths.dbPath));
        } catch {
            throw appError('DB_UNAVAILABLE', 'DBを開けません。ドライバのビット数と、DBが使用中でないかを確認してください。');
        }
    }

    // DB構造の版と保守モードを確認する
    async function readSystem(conn) {
        const rows = await conn.query('SELECT SchemaVersion, MaintenanceMode FROM T_System WHERE SystemID = 1');
        if (!rows.length || Number(rows[0].SchemaVersion) !== SCHEMA_VERSION) throw appError('SCHEMA', 'プログラムとDB構造の版が一致しません。');
        return { maintenance: toBool(rows[0].MaintenanceMode) };
    }

    // 読み取り処理を行う
    function dbRead(work) {
        return enqueue(async () => {
            const conn = await openDb();
            try {
                return await work(conn, await readSystem(conn));
            } finally {
                await conn.close();
            }
        });
    }

    // 書き込み処理を1つのトランザクションで行う
    function dbWrite(work, allowInMaintenance) {
        return enqueue(async () => {
            const conn = await openDb();
            try {
                await conn.beginTransaction();
                let result;
                try {
                    const system = await readSystem(conn);
                    if (system.maintenance && !allowInMaintenance) throw appError('MAINTENANCE', '保守モード中のため書き込みできません。');
                    result = await work(conn, system);
                } catch (err) {
                    await conn.rollback();
                    throw err;
                }
                try {
                    await conn.commit();
                } catch {
                    throw appError('UNKNOWN_RESULT', '保存結果を確認できません。再実行する前に内容を確認してください。');
                }
                return result;
            } finally {
                await conn.close();
            }
        });
    }
    // ***********************************************************************************************************************************************
    // エラーとDB操作 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 認証 開始
    // ***********************************************************************************************************************************************
    // 文字列の型と長さを検査する
    function checkText(value, min, max, label) {
        if (typeof value !== 'string' || value.length < min || value.length > max) throw appError('INPUT', `${label}は${min}～${max}文字で入力してください。`);
        return value;
    }

    // パスワードをハッシュ化する
    async function hashPassword(password, salt) {
        return (await scrypt(password, Buffer.from(salt, 'hex'), 64)).toString('hex');
    }

    // 利用者を1件取得する
    async function findUser(conn, userId) {
        const rows = await conn.query(sql`SELECT UserID, UserName, PasswordHash, Salt, [Role], MustChangePassword, FailedCount, LockedUntil, IsActive FROM M_User WHERE UserID = ${userId}`);
        return rows[0] || null;
    }

    // 画面に返す利用者情報を作る
    function publicUser(row, maintenance) {
        return { userId: row.UserID, userName: row.UserName, role: row.Role, mustChange: toBool(row.MustChangePassword), maintenance };
    }

    // 画面の起動に必要な状態を返す
    async function authStatus() {
        const base = { version: APP_VERSION, mode: mode || 'shared' };
        try {
            return await dbRead(async (conn, system) => {
                const rows = await conn.query('SELECT COUNT(*) AS UserCount FROM M_User');
                return { ...base, connected: true, maintenance: system.maintenance, setupRequired: Number(rows[0].UserCount) === 0 };
            });
        } catch (err) {
            if (!err.appCode) throw err;
            return { ...base, connected: false, maintenance: false, setupRequired: false, message: err.message };
        }
    }

    // 利用者が0件の場合だけ管理者を登録する
    async function authSetup(body) {
        const userId = checkText(body.userId, 1, 20, '個人ID');
        const userName = checkText(body.userName, 1, 50, '表示名');
        const password = checkText(body.password, PASSWORD_MIN_LENGTH, PASSWORD_MAX_LENGTH, 'パスワード');
        if (!USER_ID_PATTERN.test(userId) || userId.toUpperCase() === 'SYSTEM') throw appError('INPUT', '個人IDは半角英数と _ - で入力してください（SYSTEMは使えません）。');
        const salt = crypto.randomBytes(16).toString('hex');
        const hash = await hashPassword(password, salt);
        await dbWrite(async (conn) => {
            const rows = await conn.query('SELECT COUNT(*) AS UserCount FROM M_User');
            if (Number(rows[0].UserCount) !== 0) throw appError('CONFLICT', '管理者は登録済みです。画面を読み込み直してください。');
            const now = new Date();
            await conn.query(sql`INSERT INTO M_User (UserID, UserName, PasswordHash, Salt, [Role], MustChangePassword, PasswordChangedAt, FailedCount, IsActive, CreatedAt, CreatedBy, UpdatedAt, UpdatedBy, RowVersion) VALUES (${userId}, ${userName}, ${hash}, ${salt}, 'admin', False, ${now}, 0, True, ${now}, ${userId}, ${now}, ${userId}, 1)`);
        });
        return {};
    }

    // ログインを確認して識別値を発行する
    async function authLogin(body) {
        const userId = checkText(body.userId, 1, 20, '個人ID');
        const password = checkText(body.password, 1, PASSWORD_MAX_LENGTH, 'パスワード');
        const user = await dbWrite(async (conn, system) => {
            const row = USER_ID_PATTERN.test(userId) ? await findUser(conn, userId) : null;
            // 利用者がいない場合も同じ計算をして応答時間の差を小さくする
            const hash = await hashPassword(password, row ? row.Salt : '00'.repeat(16));
            if (!row || !toBool(row.IsActive)) return null;
            if (row.LockedUntil && new Date(String(row.LockedUntil).replace(' ', 'T')) > new Date()) return null;
            const matched = crypto.timingSafeEqual(Buffer.from(hash, 'hex'), Buffer.from(row.PasswordHash, 'hex'));
            const fails = matched ? 0 : Number(row.FailedCount) + 1;
            const isLock = fails >= LOGIN_MAX_FAILS;
            const lockedUntil = isLock ? new Date(Date.now() + LOGIN_LOCK_MS) : null;
            await conn.query(sql`UPDATE M_User SET FailedCount = ${isLock ? 0 : fails}, LockedUntil = ${lockedUntil} WHERE UserID = ${row.UserID}`);
            return matched ? publicUser(row, system.maintenance) : null;
        }, true);
        // 失敗回数を確定してからエラーを返す
        if (!user) throw appError('AUTH', 'ログインできません。入力内容を確認し、失敗が続いた場合は時間を置いてください。解決しない場合は管理者に確認してください。');
        const token = crypto.randomBytes(32).toString('hex');
        sessions.set(token, { userId: user.userId, lastAt: Date.now(), locks: new Set() });
        return { token, user };
    }

    // このログインで取得したロックを解除してログアウトする
    async function authLogout(body, context) {
        const { locks } = context.session;
        sessions.delete(context.token);
        if (!locks.size) return {};
        try {
            await dbWrite(async (conn) => {
                for (const lockToken of locks) await conn.query(sql`DELETE FROM T_EditLock WHERE LockToken = ${lockToken}`);
            }, true);
        } catch (err) {
            writeLog(paths.logDir, 'auth/logout', `unlock ${err.appCode || err.name}`); // 残ったロックは期限切れで回復する
        }
        return {};
    }

    // ログイン中の利用者を返す
    async function authMe(body, context) {
        return context.user;
    }

    // 指定した利用者のログインを無効にする
    function dropSessions(userId, exceptToken) {
        for (const [token, session] of sessions) {
            if (session.userId.toLowerCase() === userId.toLowerCase() && token !== exceptToken) sessions.delete(token);
        }
    }

    // 本人のパスワードを変更する
    async function authPassword(body, context) {
        const current = checkText(body.currentPassword, 1, PASSWORD_MAX_LENGTH, '現在のパスワード');
        const next = checkText(body.newPassword, PASSWORD_MIN_LENGTH, PASSWORD_MAX_LENGTH, '新しいパスワード');
        if (current === next) throw appError('INPUT', '現在と異なるパスワードを入力してください。');
        const salt = crypto.randomBytes(16).toString('hex');
        const hash = await hashPassword(next, salt);
        const userId = context.user.userId;
        await dbWrite(async (conn) => {
            const row = await findUser(conn, userId);
            const currentHash = await hashPassword(current, row.Salt);
            if (currentHash !== row.PasswordHash) throw appError('INPUT', '現在のパスワードが違います。');
            const now = new Date();
            await conn.query(sql`UPDATE M_User SET PasswordHash = ${hash}, Salt = ${salt}, MustChangePassword = False, PasswordChangedAt = ${now}, UpdatedAt = ${now}, UpdatedBy = ${userId}, RowVersion = RowVersion + 1 WHERE UserID = ${userId}`);
        });
        // 同じ利用者の他のログインを無効にする
        dropSessions(userId, context.token);
        return {};
    }

    // 識別値、利用状態、権限を要求のたびに確認する
    async function authorize(token, route) {
        const session = sessions.get(token);
        if (!session || Date.now() - session.lastAt > SESSION_IDLE_MS) {
            sessions.delete(token);
            throw appError('EXPIRED', 'ログインの期限が切れました。もう一度ログインしてください。');
        }
        const user = await dbRead(async (conn, system) => {
            const row = await findUser(conn, session.userId);
            return row && toBool(row.IsActive) ? publicUser(row, system.maintenance) : null;
        });
        if (!user) {
            sessions.delete(token);
            throw appError('EXPIRED', 'このアカウントは利用できません。');
        }
        if (route.auth === 'admin' && user.role !== 'admin') throw appError('FORBIDDEN', 'この操作の権限がありません。');
        if (user.mustChange && !route.allowMustChange) throw appError('MUST_CHANGE', 'パスワードを変更してください。');
        // ロックの自動更新は操作に数えない
        if (!route.keepIdle) session.lastAt = Date.now();
        return user;
    }
    // ***********************************************************************************************************************************************
    // 認証 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 受注の検索 開始
    // ***********************************************************************************************************************************************
    // 選択肢となるマスタを返す
    async function masterOptions() {
        const queries = {
            categories: 'SELECT CategoryID AS ItemID, CategoryName AS ItemName, IsActive FROM M_Category ORDER BY CategoryID',
            products: 'SELECT ProductID AS ItemID, ProductName AS ItemName, IsActive, StandardPrice FROM M_Product ORDER BY ProductID',
            customers: 'SELECT CustomerID AS ItemID, CustomerName AS ItemName, IsActive FROM M_Customer ORDER BY CustomerID',
            staff: 'SELECT StaffID AS ItemID, StaffName AS ItemName, IsActive FROM M_Staff ORDER BY StaffID',
            regions: 'SELECT RegionID AS ItemID, RegionName AS ItemName, IsActive FROM M_Region ORDER BY RegionID',
        };
        return dbRead(async (conn) => {
            const result = {};
            for (const [key, query] of Object.entries(queries)) {
                const rows = await conn.query(query);
                result[key] = Array.from(rows, (row) => ({ id: Number(row.ItemID), name: row.ItemName, active: toBool(row.IsActive), price: Number(row.StandardPrice || 0) }));
            }
            return result;
        });
    }

    // 未入力はnull、入力があれば整数の範囲を検査する
    function optionalInt(value, min, max, label) {
        if (value === undefined || value === '') return null;
        const number = typeof value === 'string' && /^\d{1,15}$/.test(value) ? Number(value) : NaN;
        if (!(number >= min && number <= max)) throw appError('INPUT', `${label}の指定が正しくありません。`);
        return number;
    }

    // 未入力はnull、入力があれば日付を検査する
    function optionalDate(value, label) {
        if (value === undefined || value === '') return null;
        const found = typeof value === 'string' ? value.match(/^(\d{4})-(\d{2})-(\d{2})$/) : null;
        const date = found ? new Date(Number(found[1]), Number(found[2]) - 1, Number(found[3])) : null;
        if (!date || Number(found[1]) < 1900 || formatDateTime(date).slice(0, 10) !== value) throw appError('INPUT', `${label}の日付が正しくありません。`);
        return date;
    }

    // 検索条件を検査してWHERE句を作る
    function buildOrderWhere(filter, user) {
        if (!filter || typeof filter !== 'object') throw appError('INPUT', '検索条件が正しくありません。');
        const where = [];
        if (filter.includeDeleted === true) {
            if (user.role !== 'admin') throw appError('FORBIDDEN', '削除済みの表示は管理者だけです。');
        } else {
            where.push('o.IsDeleted = False');
        }
        const dateFrom = optionalDate(filter.dateFrom, '受注日（開始）');
        const dateTo = optionalDate(filter.dateTo, '受注日（終了）');
        if (dateFrom) where.push(sql`o.OrderDate >= ${dateFrom}`);
        if (dateTo) {
            dateTo.setDate(dateTo.getDate() + 1); // 終了日を含めるため翌日未満にする
            where.push(sql`o.OrderDate < ${dateTo}`);
        }
        const name = checkText(filter.customerName ?? '', 0, 50, '顧客名');
        // ワイルドカードの記号は文字として検索する
        if (name) where.push(sql`c.CustomerName LIKE ${`%${name.replace(/[[%_]/g, '[$&]')}%`}`);
        const ids = [['categoryId', 'p.CategoryID', '分類'], ['productId', 'o.ProductID', '商品'], ['staffId', 'o.StaffID', '担当者'], ['regionId', 'c.RegionID', '地域']];
        for (const [key, column, label] of ids) {
            const id = optionalInt(filter[key], 1, 2147483647, label);
            if (id !== null) where.push(`${column} = ${toSqlLiteral(id)}`);
        }
        if (filter.status) {
            if (!ORDER_STATUSES.includes(filter.status)) throw appError('INPUT', '状態の指定が正しくありません。');
            where.push(sql`o.Status = ${filter.status}`);
        }
        const min = optionalInt(filter.amountMin, 0, 99999999999, '金額（下限）');
        const max = optionalInt(filter.amountMax, 0, 99999999999, '金額（上限）');
        if (min !== null) where.push(sql`(o.Quantity * o.UnitPrice) >= ${min}`);
        if (max !== null) where.push(sql`(o.Quantity * o.UnitPrice) <= ${max}`);
        return where.length ? ` WHERE ${where.join(' AND ')}` : '';
    }

    // DBの行を画面に返す受注の形にする
    function toOrderRow(row) {
        return {
            orderId: Number(row.OrderID),
            orderDate: String(row.OrderDate).slice(0, 10),
            customerName: row.CustomerName,
            productName: row.ProductName,
            staffName: row.StaffName,
            quantity: Number(row.Quantity),
            unitPrice: Number(row.UnitPrice),
            amount: Number(row.Quantity) * Number(row.UnitPrice),
            status: row.Status,
            isDeleted: toBool(row.IsDeleted),
        };
    }

    // 受注を検索し、並べ替えて1ページ分または全件を返す
    async function orderSearch(body, context) {
        if (!ORDER_SORT_KEYS.includes(body.sort) || !['asc', 'desc'].includes(body.order)) throw appError('INPUT', '並べ替えの指定が正しくありません。');
        if (!Number.isInteger(body.page) || body.page < 1) throw appError('INPUT', 'ページの指定が正しくありません。');
        const query = 'SELECT o.OrderID, o.OrderDate, c.CustomerName, p.ProductName, s.StaffName, o.Quantity, o.UnitPrice, o.Status, o.IsDeleted ' +
            'FROM ((T_Order AS o INNER JOIN M_Customer AS c ON o.CustomerID = c.CustomerID) ' +
            'INNER JOIN M_Product AS p ON o.ProductID = p.ProductID) ' +
            'INNER JOIN M_Staff AS s ON o.StaffID = s.StaffID' +
            buildOrderWhere(body.filter, context.user);
        const found = await dbRead((conn) => conn.query(query));
        const rows = Array.from(found, toOrderRow);
        // 見出しの名前を行の項目名に変換して並べ替える
        const key = body.sort === 'OrderID' ? 'orderId' : body.sort[0].toLowerCase() + body.sort.slice(1);
        const direction = body.order === 'asc' ? 1 : -1;
        rows.sort((a, b) => {
            const diff = typeof a[key] === 'number' ? a[key] - b[key] : a[key].localeCompare(b[key], 'ja');
            return diff !== 0 ? diff * direction : b.orderId - a.orderId;
        });
        // CSV出力用は全件を返す
        if (body.all === true) return { rows, total: rows.length, page: 1, pages: 1 };
        const pages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
        const page = Math.min(body.page, pages);
        return { rows: rows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE), total: rows.length, page, pages };
    }
    // ***********************************************************************************************************************************************
    // 受注の検索 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 受注の更新と編集ロック 開始
    // ***********************************************************************************************************************************************
    // 番号を検査する
    function checkRecordId(value) {
        if (!Number.isInteger(value) || value < 1 || value > 2147483647) throw appError('INPUT', '番号が正しくありません。');
        return value;
    }

    // 版番号を検査する
    function checkRowVersion(value) {
        if (!Number.isInteger(value) || value < 1) throw appError('INPUT', '版番号が正しくありません。');
        return value;
    }

    // ロックの識別値を検査する
    function checkLockToken(value) {
        if (typeof value !== 'string' || !/^[0-9a-f]{64}$/.test(value)) throw appError('INPUT', '編集の識別値が正しくありません。');
        return value;
    }

    // ロックの対象と権限を検査する
    function checkTarget(body, user) {
        const { table } = body;
        if (table === ORDER_TABLE) return { table, id: checkRecordId(body.id) };
        const isMaster = typeof table === 'string' && Object.hasOwn(MASTERS, table);
        if (table !== USER_TABLE && !isMaster) throw appError('INPUT', '対象の指定が正しくありません。');
        if (user.role !== 'admin') throw appError('FORBIDDEN', 'この操作の権限がありません。');
        return { table, id: table === USER_TABLE ? checkUserId(body.id) : checkRecordId(body.id) };
    }

    // ロックの対象のデータを取得する
    async function loadRecord(conn, table, id, user) {
        if (table === USER_TABLE) return getUser(conn, id);
        if (table !== ORDER_TABLE) return getMaster(conn, table, id);
        const order = await getOrder(conn, id);
        if (order.isDeleted && user.role !== 'admin') throw appError('CONFLICT', 'この受注は削除されています。');
        return order;
    }

    // DBの日時を変換する
    function parseDbDate(value) {
        return new Date(String(value).replace(' ', 'T'));
    }

    // 受注の入力内容を検査する
    function checkOrder(input) {
        if (!input || typeof input !== 'object') throw appError('INPUT', '入力内容が正しくありません。');
        const order = {
            orderDate: optionalDate(input.orderDate, '受注日'),
            customerId: optionalInt(input.customerId, 1, 2147483647, '顧客'),
            productId: optionalInt(input.productId, 1, 2147483647, '商品'),
            staffId: optionalInt(input.staffId, 1, 2147483647, '担当者'),
            quantity: optionalInt(input.quantity, 1, 9999, '数量'),
            unitPrice: optionalInt(input.unitPrice, 0, 9999999, '単価'),
            status: input.status,
            note: checkText(input.note ?? '', 0, 200, '備考'),
        };
        if (Object.values(order).includes(null)) throw appError('INPUT', '未入力の項目があります。');
        if (!ORDER_STATUSES.includes(order.status)) throw appError('INPUT', '状態の指定が正しくありません。');
        return order;
    }

    // 選んだマスタの存在と使用状態を確認する
    async function checkMasters(conn, order, current) {
        const targets = [['M_Customer', 'CustomerID', 'customerId', '顧客'], ['M_Product', 'ProductID', 'productId', '商品'], ['M_Staff', 'StaffID', 'staffId', '担当者']];
        for (const [table, column, key, label] of targets) {
            const rows = await conn.query(`SELECT IsActive FROM ${table} WHERE ${column} = ${toSqlLiteral(order[key])}`);
            const unchanged = current && current[key] === order[key];
            if (!rows.length || (!toBool(rows[0].IsActive) && !unchanged)) throw appError('INPUT', `選んだ${label}は使用できません。`);
        }
    }

    // 受注を1件取得する
    async function getOrder(conn, orderId) {
        const rows = await conn.query(sql`SELECT OrderID, OrderDate, CustomerID, ProductID, StaffID, Quantity, UnitPrice, Status, [Note], IsDeleted, RowVersion FROM T_Order WHERE OrderID = ${orderId}`);
        if (!rows.length) throw appError('CONFLICT', '対象の受注がありません。一覧を読み込み直してください。');
        const row = rows[0];
        return {
            orderDate: String(row.OrderDate).slice(0, 10),
            customerId: Number(row.CustomerID),
            productId: Number(row.ProductID),
            staffId: Number(row.StaffID),
            quantity: Number(row.Quantity),
            unitPrice: Number(row.UnitPrice),
            status: row.Status,
            note: row.Note ?? '',
            isDeleted: toBool(row.IsDeleted),
            rowVersion: Number(row.RowVersion),
        };
    }

    // 主キーの重複でほかの編集を判定してロックを取得する
    async function lockAcquire(body, context) {
        const { table, id } = checkTarget(body, context.user);
        const lockToken = crypto.randomBytes(32).toString('hex');
        const result = await dbWrite(async (conn) => {
            const record = await loadRecord(conn, table, id, context.user);
            const now = new Date();
            try {
                await conn.query(sql`INSERT INTO T_EditLock (TableName, RecordID, LockToken, UserID, PcName, StartedAt, HeartbeatAt) VALUES (${table}, ${String(id)}, ${lockToken}, ${context.user.userId}, ${PC_NAME}, ${now}, ${now})`);
                return { status: 'ok', token: lockToken, record };
            } catch (err) {
                const rows = await conn.query(sql`SELECT UserID, PcName, StartedAt, HeartbeatAt FROM T_EditLock WHERE TableName = ${table} AND RecordID = ${String(id)}`);
                if (!rows.length) throw err;
                const lock = rows[0];
                const users = await conn.query(sql`SELECT UserName FROM M_User WHERE UserID = ${lock.UserID}`);
                return {
                    status: 'locked',
                    record,
                    expired: Date.now() - parseDbDate(lock.HeartbeatAt).getTime() > LOCK_EXPIRE_MS,
                    holder: {
                        userId: lock.UserID,
                        userName: users.length ? users[0].UserName : lock.UserID,
                        pcName: lock.PcName,
                        startedAt: String(lock.StartedAt).slice(0, 19),
                        heartbeatAt: String(lock.HeartbeatAt).slice(0, 19),
                    },
                };
            }
        });
        if (result.status === 'ok') context.session.locks.add(lockToken);
        return result;
    }

    // 確認した時点から変わっていない期限切れのロックを引き継ぐ
    async function lockTakeover(body, context) {
        const { table, id } = checkTarget(body, context.user);
        const holderId = checkText(body.holderId, 1, 20, '編集者');
        const seen = typeof body.heartbeatAt === 'string' ? parseDbDate(body.heartbeatAt) : new Date(NaN);
        if (Number.isNaN(seen.getTime()) || Date.now() - seen.getTime() <= LOCK_EXPIRE_MS) throw appError('CONFLICT', 'このロックは引き継げません。');
        const lockToken = crypto.randomBytes(32).toString('hex');
        const record = await dbWrite(async (conn) => {
            const now = new Date();
            const result = await conn.query(sql`UPDATE T_EditLock SET LockToken = ${lockToken}, UserID = ${context.user.userId}, PcName = ${PC_NAME}, StartedAt = ${now}, HeartbeatAt = ${now} WHERE TableName = ${table} AND RecordID = ${String(id)} AND UserID = ${holderId} AND HeartbeatAt = ${seen}`);
            if (Number(result.count) !== 1) throw appError('CONFLICT', 'ロックの状態が変わりました。開き直してください。');
            return loadRecord(conn, table, id, context.user);
        });
        context.session.locks.add(lockToken);
        return { status: 'ok', token: lockToken, record };
    }

    // 自分のロックが期限内に残っていることを確認して更新する
    async function touchLock(conn, table, id, lockToken, userId) {
        const now = new Date();
        const limit = new Date(now.getTime() - LOCK_EXPIRE_MS);
        const result = await conn.query(sql`UPDATE T_EditLock SET HeartbeatAt = ${now} WHERE TableName = ${table} AND RecordID = ${String(id)} AND LockToken = ${lockToken} AND UserID = ${userId} AND HeartbeatAt >= ${limit}`);
        if (Number(result.count) !== 1) throw appError('CONFLICT', '編集の権利がなくなりました。開き直して内容を確認してください。');
    }

    // 保存を終えたロックを削除する
    async function deleteLock(conn, table, id) {
        await conn.query(sql`DELETE FROM T_EditLock WHERE TableName = ${table} AND RecordID = ${String(id)}`);
    }

    // 編集中の時刻を更新する
    async function lockHeartbeat(body, context) {
        const { table, id } = checkTarget(body, context.user);
        const lockToken = checkLockToken(body.lockToken);
        await dbWrite((conn) => touchLock(conn, table, id, lockToken, context.user.userId), true);
        // 画面で操作があった場合だけログインの期限を延ばす
        if (body.active === true) context.session.lastAt = Date.now();
        return {};
    }

    // 自分のロックを解除する
    async function lockRelease(body, context) {
        const { table, id } = checkTarget(body, context.user);
        const lockToken = checkLockToken(body.lockToken);
        await dbWrite((conn) => conn.query(sql`DELETE FROM T_EditLock WHERE TableName = ${table} AND RecordID = ${String(id)} AND LockToken = ${lockToken} AND UserID = ${context.user.userId}`).then(() => null), true);
        context.session.locks.delete(lockToken);
        return {};
    }

    // 受注を新規登録する
    async function orderCreate(body, context) {
        const order = checkOrder(body.order);
        const userId = context.user.userId;
        const orderId = await dbWrite(async (conn) => {
            await checkMasters(conn, order, null);
            const now = new Date();
            await conn.query(sql`INSERT INTO T_Order (OrderDate, CustomerID, ProductID, StaffID, Quantity, UnitPrice, Status, [Note], IsDeleted, CreatedAt, CreatedBy, UpdatedAt, UpdatedBy, RowVersion) VALUES (${order.orderDate}, ${order.customerId}, ${order.productId}, ${order.staffId}, ${order.quantity}, ${order.unitPrice}, ${order.status}, ${order.note}, False, ${now}, ${userId}, ${now}, ${userId}, 1)`);
            const rows = await conn.query('SELECT @@IDENTITY AS NewID');
            return Number(rows[0].NewID);
        });
        return { orderId };
    }

    // ロックと版番号を確認して受注を書き換える
    async function writeLockedOrder(body, context, apply) {
        const orderId = checkRecordId(body.orderId);
        const lockToken = checkLockToken(body.lockToken);
        const rowVersion = checkRowVersion(body.rowVersion);
        await dbWrite(async (conn) => {
            await touchLock(conn, ORDER_TABLE, orderId, lockToken, context.user.userId);
            const result = await apply(conn, orderId, rowVersion);
            if (Number(result.count) !== 1) throw appError('CONFLICT', 'ほかの操作で内容が変わりました。開き直して確認してください。');
            await deleteLock(conn, ORDER_TABLE, orderId);
        });
        context.session.locks.delete(lockToken);
        return {};
    }

    // 受注を更新する
    async function orderUpdate(body, context) {
        const order = checkOrder(body.order);
        return writeLockedOrder(body, context, async (conn, orderId, rowVersion) => {
            await checkMasters(conn, order, await getOrder(conn, orderId));
            return conn.query(sql`UPDATE T_Order SET OrderDate = ${order.orderDate}, CustomerID = ${order.customerId}, ProductID = ${order.productId}, StaffID = ${order.staffId}, Quantity = ${order.quantity}, UnitPrice = ${order.unitPrice}, Status = ${order.status}, [Note] = ${order.note}, UpdatedAt = ${new Date()}, UpdatedBy = ${context.user.userId}, RowVersion = RowVersion + 1 WHERE OrderID = ${orderId} AND RowVersion = ${rowVersion} AND IsDeleted = False`);
        });
    }

    // 削除フラグを切り替える
    function setDeleted(body, context, isDeleted) {
        return writeLockedOrder(body, context, (conn, orderId, rowVersion) =>
            conn.query(sql`UPDATE T_Order SET IsDeleted = ${isDeleted}, UpdatedAt = ${new Date()}, UpdatedBy = ${context.user.userId}, RowVersion = RowVersion + 1 WHERE OrderID = ${orderId} AND RowVersion = ${rowVersion} AND IsDeleted = ${!isDeleted}`));
    }

    // 受注を削除する
    function orderDelete(body, context) {
        return setDeleted(body, context, true);
    }

    // 受注を復元する
    function orderRestore(body, context) {
        return setDeleted(body, context, false);
    }
    // ***********************************************************************************************************************************************
    // 受注の更新と編集ロック 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // ダッシュボードと集計 開始
    // ***********************************************************************************************************************************************
    // 集計の軸ごとに、行のキーと表示名を返す
    const AXES = {
        month: (row) => [row.orderDate.slice(0, 7), row.orderDate.slice(0, 7)],
        year: (row) => [row.orderDate.slice(0, 4), `${row.orderDate.slice(0, 4)}年`],
        category: (row) => [String(row.categoryId), row.categoryName],
        product: (row) => [String(row.productId), row.productName],
        customer: (row) => [String(row.customerId), row.customerName],
        staff: (row) => [String(row.staffId), row.staffName],
        region: (row) => [String(row.regionId), row.regionName],
    };

    // 軸の指定を検査する
    function checkAxis(value) {
        if (typeof value !== 'string' || !Object.hasOwn(AXES, value)) throw appError('INPUT', '軸の指定が正しくありません。');
        return value;
    }

    // 削除済みとキャンセルを除いた受注を読み込む
    async function loadSales(conn, dateFrom, dateTo, user) {
        const query = 'SELECT o.OrderID, o.OrderDate, c.CustomerID, c.CustomerName, r.RegionID, r.RegionName, p.ProductID, p.ProductName, g.CategoryID, g.CategoryName, s.StaffID, s.StaffName, o.Quantity, o.UnitPrice, o.Status, o.IsDeleted ' +
            'FROM ((((T_Order AS o INNER JOIN M_Customer AS c ON o.CustomerID = c.CustomerID) ' +
            'INNER JOIN M_Region AS r ON c.RegionID = r.RegionID) ' +
            'INNER JOIN M_Product AS p ON o.ProductID = p.ProductID) ' +
            'INNER JOIN M_Category AS g ON p.CategoryID = g.CategoryID) ' +
            'INNER JOIN M_Staff AS s ON o.StaffID = s.StaffID' +
            buildOrderWhere({ dateFrom, dateTo }, user) + sql` AND o.Status <> ${'キャンセル'}`;
        const found = await conn.query(query);
        return Array.from(found, (row) => ({
            ...toOrderRow(row),
            customerId: Number(row.CustomerID),
            regionId: Number(row.RegionID),
            regionName: row.RegionName,
            productId: Number(row.ProductID),
            categoryId: Number(row.CategoryID),
            categoryName: row.CategoryName,
            staffId: Number(row.StaffID),
        }));
    }

    // 月別目標を読み込む
    async function loadTargets(conn) {
        const rows = await conn.query('SELECT TargetMonth, TargetAmount FROM M_Target WHERE IsActive = True');
        return Object.fromEntries(Array.from(rows, (row) => [String(row.TargetMonth).slice(0, 7), Number(row.TargetAmount)]));
    }

    // 今月の数値と直近の推移を返す
    async function dashboard(body, context) {
        const now = new Date();
        const year = now.getFullYear();
        const month = now.getMonth();
        const dateText = (date) => formatDateTime(date).slice(0, 10);
        const monthKey = (offset) => dateText(new Date(year, month + offset, 1)).slice(0, 7);
        const months = Array.from({ length: DASHBOARD_MONTHS }, (v, i) => monthKey(i - DASHBOARD_MONTHS + 1));
        // 前年同月を含めて読み込む
        const { rows, targets } = await dbRead(async (conn) => ({
            rows: await loadSales(conn, dateText(new Date(year, month - DASHBOARD_MONTHS, 1)), dateText(new Date(year, month + 1, 0)), context.user),
            targets: await loadTargets(conn),
        }));
        const sales = {};
        const categories = new Map();
        let count = 0;
        for (const row of rows) {
            const key = row.orderDate.slice(0, 7);
            sales[key] = (sales[key] || 0) + row.amount;
            if (key === monthKey(0)) count += 1;
            if (!months.includes(key)) continue;
            const category = categories.get(row.categoryId) || { key: String(row.categoryId), label: row.categoryName, amount: 0 };
            category.amount += row.amount;
            categories.set(row.categoryId, category);
        }
        return {
            sales: sales[monthKey(0)] || 0,
            count,
            target: targets[monthKey(0)] || 0,
            lastYearSales: sales[monthKey(-12)] || 0,
            monthly: months.map((key) => ({ month: key, sales: sales[key] || 0, target: targets[key] ?? null })),
            categories: [...categories.values()].sort((a, b) => Number(a.key) - Number(b.key)),
        };
    }

    // 指定した軸で集計する
    async function summaryData(body, context) {
        const axisMain = checkAxis(body.axisMain);
        const axisSub = body.axisSub ? checkAxis(body.axisSub) : '';
        if (axisMain === axisSub) throw appError('INPUT', '軸1と軸2は別の項目にしてください。');
        const { rows, targets } = await dbRead(async (conn) => ({
            rows: await loadSales(conn, body.dateFrom, body.dateTo, context.user),
            targets: await loadTargets(conn),
        }));
        const mains = new Map();
        const subs = new Map();
        const cells = new Map();
        for (const row of rows) {
            const [main, mainLabel] = AXES[axisMain](row);
            const [sub, subLabel] = axisSub ? AXES[axisSub](row) : ['', ''];
            mains.set(main, mainLabel);
            if (axisSub) subs.set(sub, subLabel);
            const id = `${main}\t${sub}`;
            const cell = cells.get(id) || { main, sub, amount: 0, quantity: 0, count: 0 };
            cell.amount += row.amount;
            cell.quantity += row.quantity;
            cell.count += 1;
            cells.set(id, cell);
        }
        // 年月と番号の順に並べる
        const sorted = (map) => [...map].sort((a, b) => a[0].localeCompare(b[0], 'ja', { numeric: true })).map(([key, label]) => ({ key, label }));
        return { mains: sorted(mains), subs: sorted(subs), cells: [...cells.values()], targets };
    }

    // 集計の一部に該当する明細を返す
    async function summaryDetail(body, context) {
        const axisMain = checkAxis(body.axisMain);
        const axisSub = body.axisSub ? checkAxis(body.axisSub) : '';
        const mainKey = checkText(body.mainKey, 1, 20, '項目');
        const subKey = axisSub ? checkText(body.subKey, 1, 20, '項目') : '';
        const rows = await dbRead((conn) => loadSales(conn, body.dateFrom, body.dateTo, context.user));
        const matched = rows.filter((row) => AXES[axisMain](row)[0] === mainKey && (!axisSub || AXES[axisSub](row)[0] === subKey));
        matched.sort((a, b) => b.orderDate.localeCompare(a.orderDate) || b.orderId - a.orderId);
        return { rows: matched };
    }
    // ***********************************************************************************************************************************************
    // ダッシュボードと集計 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // マスタ管理 開始
    // ***********************************************************************************************************************************************
    // マスタの種類を検査する
    function checkMasterType(value) {
        if (typeof value !== 'string' || !Object.hasOwn(MASTERS, value)) throw appError('INPUT', '対象の指定が正しくありません。');
        return value;
    }

    // マスタの取得に使う項目名を並べる
    function masterColumns(type) {
        const { idColumn, fields } = MASTERS[type];
        return [idColumn, ...fields.map((field) => field.column), 'IsActive', 'RowVersion'].join(', ');
    }

    // DBの行を画面に返すマスタの形にする
    function toMasterRecord(type, row) {
        const { idColumn, fields } = MASTERS[type];
        const values = {};
        for (const field of fields) {
            const value = row[field.column];
            if (field.type === 'text') values[field.key] = value;
            else values[field.key] = field.type === 'month' ? String(value).slice(0, 7) : Number(value);
        }
        return { id: Number(row[idColumn]), active: toBool(row.IsActive), rowVersion: Number(row.RowVersion), values };
    }

    // マスタを1件取得する
    async function getMaster(conn, type, id) {
        const rows = await conn.query(`SELECT ${masterColumns(type)} FROM ${type} WHERE ${MASTERS[type].idColumn} = ${toSqlLiteral(id)}`);
        if (!rows.length) throw appError('CONFLICT', '対象のデータがありません。一覧を読み込み直してください。');
        return toMasterRecord(type, rows[0]);
    }

    // マスタの一覧と選択肢を返す
    async function masterList(body) {
        const type = checkMasterType(body.type);
        const def = MASTERS[type];
        return dbRead(async (conn) => {
            const found = await conn.query(`SELECT ${masterColumns(type)} FROM ${type} ORDER BY ${def.sortColumn || def.idColumn}`);
            const refs = {};
            for (const field of def.fields.filter((item) => item.type === 'ref')) {
                const { idColumn, fields } = MASTERS[field.ref];
                const rows = await conn.query(`SELECT ${idColumn} AS ItemID, ${fields[0].column} AS ItemName, IsActive FROM ${field.ref} ORDER BY ${idColumn}`);
                refs[field.ref] = Array.from(rows, (row) => ({ id: Number(row.ItemID), name: row.ItemName, active: toBool(row.IsActive) }));
            }
            return { rows: Array.from(found, (row) => toMasterRecord(type, row)), refs };
        });
    }

    // マスタの入力内容を検査する
    function checkMasterValues(type, input) {
        if (!input || typeof input !== 'object') throw appError('INPUT', '入力内容が正しくありません。');
        const values = {};
        for (const field of MASTERS[type].fields) {
            const raw = input[field.key];
            if (field.type === 'text') values[field.key] = checkText(typeof raw === 'string' ? raw.trim() : raw, 1, NAME_MAX_LENGTH, field.label);
            else if (field.type === 'month') values[field.key] = optionalDate(raw ? `${raw}-01` : '', field.label);
            else values[field.key] = optionalInt(raw, field.min ?? 1, field.max ?? 2147483647, field.label);
            if (values[field.key] === null) throw appError('INPUT', `${field.label}を入力してください。`);
        }
        return values;
    }

    // 選んだ分類や地域と、目標の月の重複を確認する
    async function checkMasterRelations(conn, type, id, values, current) {
        for (const field of MASTERS[type].fields.filter((item) => item.type === 'ref')) {
            const rows = await conn.query(`SELECT IsActive FROM ${field.ref} WHERE ${MASTERS[field.ref].idColumn} = ${toSqlLiteral(values[field.key])}`);
            const unchanged = current && current.values[field.key] === values[field.key];
            if (!rows.length || (!toBool(rows[0].IsActive) && !unchanged)) throw appError('INPUT', `選んだ${field.label}は使用できません。`);
        }
        if (type !== 'M_Target') return;
        const rows = await conn.query(sql`SELECT COUNT(*) AS SameCount FROM M_Target WHERE TargetMonth = ${values.month} AND TargetID <> ${id}`);
        if (Number(rows[0].SameCount) !== 0) throw appError('INPUT', 'この月の目標は登録済みです。');
    }

    // マスタを登録または更新する
    async function masterSave(body, context) {
        const type = checkMasterType(body.type);
        const { idColumn, fields } = MASTERS[type];
        const values = checkMasterValues(type, body.values);
        if (typeof body.active !== 'boolean') throw appError('INPUT', '使用状態の指定が正しくありません。');
        const isNew = body.id === 0;
        const id = isNew ? 0 : checkRecordId(body.id);
        const lockToken = isNew ? '' : checkLockToken(body.lockToken);
        const rowVersion = isNew ? 0 : checkRowVersion(body.rowVersion);
        const userId = context.user.userId;
        await dbWrite(async (conn) => {
            const now = new Date();
            if (isNew) {
                await checkMasterRelations(conn, type, id, values, null);
                // 番号は最大値の次を使う
                const rows = await conn.query(`SELECT MAX(${idColumn}) AS MaxID FROM ${type}`);
                const newId = Number(rows[0].MaxID || 0) + 1;
                const columns = [idColumn, ...fields.map((field) => field.column), 'IsActive', 'CreatedAt', 'CreatedBy', 'UpdatedAt', 'UpdatedBy', 'RowVersion'];
                const data = [newId, ...fields.map((field) => values[field.key]), body.active, now, userId, now, userId, 1];
                await conn.query(`INSERT INTO ${type} (${columns.join(', ')}) VALUES (${data.map(toSqlLiteral).join(', ')})`);
                return;
            }
            await touchLock(conn, type, id, lockToken, userId);
            await checkMasterRelations(conn, type, id, values, await getMaster(conn, type, id));
            const sets = fields.map((field) => `${field.column} = ${toSqlLiteral(values[field.key])}`).join(', ');
            const result = await conn.query(`UPDATE ${type} SET ${sets}, ` +
                sql`IsActive = ${body.active}, UpdatedAt = ${now}, UpdatedBy = ${userId}, RowVersion = RowVersion + 1` +
                ` WHERE ${idColumn} = ${toSqlLiteral(id)} AND RowVersion = ${toSqlLiteral(rowVersion)}`);
            if (Number(result.count) !== 1) throw appError('CONFLICT', 'ほかの操作で内容が変わりました。開き直して確認してください。');
            await deleteLock(conn, type, id);
        });
        context.session.locks.delete(lockToken);
        return {};
    }
    // ***********************************************************************************************************************************************
    // マスタ管理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 利用者管理 開始
    // ***********************************************************************************************************************************************
    // 個人IDを検査する
    function checkUserId(value) {
        if (typeof value !== 'string' || !USER_ID_PATTERN.test(value) || value.toUpperCase() === 'SYSTEM') throw appError('INPUT', '個人IDは半角英数と _ - の1～20文字で入力してください（SYSTEMは使えません）。');
        return value;
    }

    // DBの行を画面に返す利用者の形にする（パスワードの情報は含めない）
    function toUserRecord(row) {
        return { userId: row.UserID, userName: row.UserName, role: row.Role, active: toBool(row.IsActive), rowVersion: Number(row.RowVersion) };
    }

    // 利用者の管理情報を1件取得する
    async function getUser(conn, userId) {
        const rows = await conn.query(sql`SELECT UserID, UserName, [Role], IsActive, RowVersion FROM M_User WHERE UserID = ${userId}`);
        if (!rows.length) throw appError('CONFLICT', '対象の利用者がいません。一覧を読み込み直してください。');
        return toUserRecord(rows[0]);
    }

    // 利用者の一覧を返す
    async function userList() {
        const found = await dbRead((conn) => conn.query('SELECT UserID, UserName, [Role], IsActive, RowVersion FROM M_User ORDER BY UserID'));
        return { rows: Array.from(found, toUserRecord) };
    }

    // 利用者を追加または更新する
    async function userSave(body, context) {
        const userId = checkUserId(body.userId);
        const userName = checkText(body.userName, 1, NAME_MAX_LENGTH, '表示名');
        const { role, active } = body;
        if (typeof role !== 'string' || !Object.hasOwn(USER_ROLES, role) || typeof active !== 'boolean') throw appError('INPUT', '権限か利用状態の指定が正しくありません。');
        const editorId = context.user.userId;
        if (body.isNew === true) {
            const password = checkText(body.password, PASSWORD_MIN_LENGTH, PASSWORD_MAX_LENGTH, '仮パスワード');
            const salt = crypto.randomBytes(16).toString('hex');
            const hash = await hashPassword(password, salt);
            await dbWrite(async (conn) => {
                if (await findUser(conn, userId)) throw appError('CONFLICT', 'この個人IDは登録済みです。');
                const now = new Date();
                await conn.query(sql`INSERT INTO M_User (UserID, UserName, PasswordHash, Salt, [Role], MustChangePassword, PasswordChangedAt, FailedCount, IsActive, CreatedAt, CreatedBy, UpdatedAt, UpdatedBy, RowVersion) VALUES (${userId}, ${userName}, ${hash}, ${salt}, ${role}, True, ${now}, 0, ${active}, ${now}, ${editorId}, ${now}, ${editorId}, 1)`);
            });
            return {};
        }
        const lockToken = checkLockToken(body.lockToken);
        const rowVersion = checkRowVersion(body.rowVersion);
        await dbWrite(async (conn) => {
            await touchLock(conn, USER_TABLE, userId, lockToken, editorId);
            const current = await getUser(conn, userId);
            // 最後の管理者は停止や降格をさせない
            if (current.role === 'admin' && current.active && (role !== 'admin' || !active)) {
                const rows = await conn.query(sql`SELECT COUNT(*) AS AdminCount FROM M_User WHERE [Role] = 'admin' AND IsActive = True AND UserID <> ${userId}`);
                if (Number(rows[0].AdminCount) === 0) throw appError('CONFLICT', '最後の管理者は、停止や権限の変更ができません。');
            }
            const result = await conn.query(sql`UPDATE M_User SET UserName = ${userName}, [Role] = ${role}, IsActive = ${active}, UpdatedAt = ${new Date()}, UpdatedBy = ${editorId}, RowVersion = RowVersion + 1 WHERE UserID = ${userId} AND RowVersion = ${rowVersion}`);
            if (Number(result.count) !== 1) throw appError('CONFLICT', 'ほかの操作で内容が変わりました。開き直して確認してください。');
            await deleteLock(conn, USER_TABLE, userId);
        });
        context.session.locks.delete(lockToken);
        // 停止した利用者のログインは無効にする
        if (!active) dropSessions(userId, '');
        return {};
    }

    // 仮パスワードを再発行する
    async function userReissue(body, context) {
        const userId = checkUserId(body.userId);
        const editorId = context.user.userId;
        if (userId.toLowerCase() === editorId.toLowerCase()) throw appError('INPUT', '本人のパスワードはパスワード変更画面で変えてください。');
        const password = checkText(body.password, PASSWORD_MIN_LENGTH, PASSWORD_MAX_LENGTH, '仮パスワード');
        const lockToken = checkLockToken(body.lockToken);
        const rowVersion = checkRowVersion(body.rowVersion);
        const salt = crypto.randomBytes(16).toString('hex');
        const hash = await hashPassword(password, salt);
        await dbWrite(async (conn) => {
            await touchLock(conn, USER_TABLE, userId, lockToken, editorId);
            const result = await conn.query(sql`UPDATE M_User SET PasswordHash = ${hash}, Salt = ${salt}, MustChangePassword = True, FailedCount = 0, LockedUntil = NULL, UpdatedAt = ${new Date()}, UpdatedBy = ${editorId}, RowVersion = RowVersion + 1 WHERE UserID = ${userId} AND RowVersion = ${rowVersion}`);
            if (Number(result.count) !== 1) throw appError('CONFLICT', 'ほかの操作で内容が変わりました。開き直して確認してください。');
            await deleteLock(conn, USER_TABLE, userId);
        });
        context.session.locks.delete(lockToken);
        dropSessions(userId, '');
        return {};
    }
    // ***********************************************************************************************************************************************
    // 利用者管理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // システム管理 開始
    // ***********************************************************************************************************************************************
    const BACKUP_PATTERN = new RegExp(`^${APP_NAME}_\\d{8}_\\d{6}\\.accdb$`);

    // 保守モード中であることを確認する
    function checkMaintenance(system) {
        if (!system.maintenance) throw appError('CONFLICT', '保守モードを開始してから実行してください。');
    }

    // 保守モードを切り替え、実施者と日時を記録する
    async function systemMaintenance(body, context) {
        if (typeof body.enabled !== 'boolean') throw appError('INPUT', '指定が正しくありません。');
        await dbWrite((conn) => conn.query(sql`UPDATE T_System SET MaintenanceMode = ${body.enabled}, MaintenanceBy = ${context.user.userId}, MaintenanceAt = ${new Date()} WHERE SystemID = 1`), true);
        return {};
    }

    // 古いバックアップを削除する
    function pruneBackups() {
        const names = fs.readdirSync(paths.backupDir).filter((name) => BACKUP_PATTERN.test(name)).sort();
        for (const name of names.slice(0, -BACKUP_KEEP)) fs.unlinkSync(path.join(paths.backupDir, name));
    }

    // ほかの接続が閉じるのを、回数を限って待つ
    async function waitForUnlock() {
        const lockFile = paths.dbPath.replace(/\.accdb$/, '.laccdb');
        for (let i = 0; i < 10; i++) {
            if (!fs.existsSync(lockFile)) return;
            await new Promise((resolve) => setTimeout(resolve, 300));
        }
        throw appError('BACKUP', 'DBが使用中のためバックアップできません。ほかの利用者の操作とAccessを終了してから実行してください。');
    }

    // DBをコピーしてバックアップを作る
    async function createBackup() {
        await dbRead(async (conn, system) => checkMaintenance(system));
        return enqueue(async () => {
            await waitForUnlock();
            const stamp = formatDateTime(new Date()).replace(/[-:]/g, '').replace(' ', '_');
            const name = `${APP_NAME}_${stamp}.accdb`;
            try {
                fs.mkdirSync(paths.backupDir, { recursive: true });
                fs.copyFileSync(paths.dbPath, path.join(paths.backupDir, name));
            } catch (err) {
                writeLog(paths.logDir, 'backup', err.code || err.name);
                throw appError('BACKUP', 'バックアップできませんでした。保存先を確認してください。');
            }
            try {
                pruneBackups();
            } catch (err) {
                writeLog(paths.logDir, 'backup', `prune ${err.code || err.name}`); // 作成は済んでいるため続行する
            }
            return name;
        });
    }

    // 手動でバックアップする
    async function systemBackup() {
        return { name: await createBackup() };
    }

    // 同じ種から同じ順で乱数を返す関数を作る
    function createRandom(seed) {
        let state = seed >>> 0;
        return () => {
            state = (state + 0x6D2B79F5) >>> 0;
            let t = state;
            t = Math.imul(t ^ (t >>> 15), t | 1);
            t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
            return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
        };
    }

    // 1行を追加する
    function insertRow(conn, table, values) {
        const columns = Object.keys(values).join(', ');
        return conn.query(`INSERT INTO ${table} (${columns}) VALUES (${Object.values(values).map(toSqlLiteral).join(', ')})`);
    }

    // 架空のマスタを登録して、受注の作成に使う値を返す
    async function insertDemoMasters(conn, audit) {
        const regions = [['関東', 18], ['関西', 12], ['中部', 9], ['九州', 6], ['北海道', 5]];
        const categories = [
            ['OA機器', [['ノートPC', 98000], ['モニター', 24800], ['プリンター', 42000], ['ネットワーク機器', 18000], ['ラベルプリンター', 15800]]],
            ['オフィス家具', [['事務デスク', 28000], ['事務いす', 15800], ['会議テーブル', 44800], ['書庫', 36000], ['パーティション', 14800]]],
            ['事務用品', [['コピー用紙（箱）', 2800], ['トナー', 12800], ['ファイルセット', 1500], ['ラベル用紙', 1600], ['ボールペンセット', 900]]],
            ['防災・生活用品', [['非常食セット', 5200], ['飲料水（箱）', 1800], ['救急箱', 3800], ['懐中電灯', 1200], ['ヘルメット', 2400]]],
        ];
        const staff = ['佐藤 一郎', '鈴木 花子', '高橋 健', '田中 美咲', '伊藤 大輔', '中村 彩', '小林 直人', '山本 由美'];
        const customers = ['さくら', 'あおば', 'みどり', 'しおかぜ', 'わかば', 'つばさ', 'ほしぞら', 'ひまわり', 'こもれび', 'あさひ']
            .flatMap((head) => ['商事', '物産', 'システム', '工業', 'サービス'].map((tail) => `${head}${tail}（架空）`));
        const regionIds = regions.flatMap(([, count], i) => Array(count).fill(i + 1));
        const prices = [];
        for (const [i, [name]] of regions.entries()) await insertRow(conn, 'M_Region', { RegionID: i + 1, RegionName: name, ...audit });
        for (const [i, [name, products]] of categories.entries()) {
            await insertRow(conn, 'M_Category', { CategoryID: i + 1, CategoryName: name, ...audit });
            for (const [productName, price] of products) {
                prices.push(price);
                await insertRow(conn, 'M_Product', { ProductID: prices.length, ProductName: productName, CategoryID: i + 1, StandardPrice: price, ...audit });
            }
        }
        for (const [i, name] of staff.entries()) await insertRow(conn, 'M_Staff', { StaffID: i + 1, StaffName: name, ...audit });
        // 地域が番号順に固まらないように割り当てる
        for (const [i, name] of customers.entries()) await insertRow(conn, 'M_Customer', { CustomerID: i + 1, CustomerName: name, RegionID: regionIds[(i * 7) % regionIds.length], ...audit });
        return { prices, staffCount: staff.length, customerCount: customers.length };
    }

    // 直近24か月分の受注と月別目標を登録して、受注件数を返す
    async function insertDemoOrders(conn, audit, masters) {
        const SEASON = [85, 90, 135, 110, 90, 95, 100, 80, 115, 100, 100, 110];
        const now = new Date();
        const random = createRandom(now.getFullYear() * 100 + now.getMonth() + 1);
        const pick = (count) => Math.floor(random() * count);
        const { IsActive, ...orderAudit } = audit;
        let total = 0;
        for (let i = 0; i < 24; i++) {
            const first = new Date(now.getFullYear(), now.getMonth() - 23 + i, 1);
            const lastDay = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
            const weekdays = Array.from({ length: lastDay }, (v, d) => d + 1)
                .filter((day) => new Date(first.getFullYear(), first.getMonth(), day).getDay() % 6 !== 0);
            const count = Math.round((i < 12 ? 118 : 132) * SEASON[first.getMonth()] / 100);
            const days = Array.from({ length: count }, () => weekdays[pick(weekdays.length)]).sort((a, b) => a - b);
            let sales = 0;
            for (const day of days) {
                const productIndex = pick(masters.prices.length);
                const price = masters.prices[productIndex];
                const quantity = 1 + pick(price >= 10000 ? 5 : 30);
                const rate = random();
                let status = '完了';
                if (rate < 0.05) status = 'キャンセル';
                else if (i === 23 && rate < 0.4) status = '受付';
                else if ((i === 23 && rate < 0.7) || (i === 22 && rate < 0.2)) status = '出荷済';
                if (status !== 'キャンセル') sales += price * quantity;
                await insertRow(conn, 'T_Order', {
                    OrderDate: new Date(first.getFullYear(), first.getMonth(), day),
                    CustomerID: 1 + pick(masters.customerCount),
                    ProductID: productIndex + 1,
                    StaffID: 1 + pick(masters.staffCount),
                    Quantity: quantity,
                    UnitPrice: price,
                    Status: status,
                    '[Note]': '',
                    IsDeleted: false,
                    ...orderAudit,
                });
            }
            total += count;
            const target = Math.round(sales * (0.92 + random() * 0.18) / 10000) * 10000;
            await insertRow(conn, 'M_Target', { TargetID: i + 1, TargetMonth: first, TargetAmount: target, ...audit });
        }
        return total;
    }

    // バックアップしてから、利用者以外のデータを作り直す
    async function systemInitialize(body, context) {
        const backup = await createBackup();
        const count = await dbWrite(async (conn, system) => {
            checkMaintenance(system);
            // 参照する側の表から削除する
            for (const table of ['T_EditLock', 'T_Order', 'M_Target', 'M_Product', 'M_Customer', 'M_Category', 'M_Staff', 'M_Region']) {
                await conn.query(`DELETE FROM ${table}`);
            }
            const now = new Date();
            const audit = { IsActive: true, CreatedAt: now, CreatedBy: 'SYSTEM', UpdatedAt: now, UpdatedBy: 'SYSTEM', RowVersion: 1 };
            return insertDemoOrders(conn, audit, await insertDemoMasters(conn, audit));
        }, true);
        context.session.locks.clear();
        return { backup, count };
    }
    // ***********************************************************************************************************************************************
    // システム管理 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 通信 開始
    // ***********************************************************************************************************************************************
    // 経路の一覧
    const ROUTES = {
        'auth/status': { handler: authStatus, auth: 'none' },
        'auth/setup': { handler: authSetup, auth: 'none' },
        'auth/login': { handler: authLogin, auth: 'none' },
        'auth/logout': { handler: authLogout, auth: 'user', allowMustChange: true },
        'auth/me': { handler: authMe, auth: 'user', allowMustChange: true },
        'auth/password': { handler: authPassword, auth: 'user', allowMustChange: true },
        'master/options': { handler: masterOptions, auth: 'user' },
        'master/list': { handler: masterList, auth: 'admin' },
        'master/save': { handler: masterSave, auth: 'admin' },
        'user/list': { handler: userList, auth: 'admin' },
        'user/save': { handler: userSave, auth: 'admin' },
        'user/reissue': { handler: userReissue, auth: 'admin' },
        'order/search': { handler: orderSearch, auth: 'user' },
        'order/create': { handler: orderCreate, auth: 'user' },
        'order/update': { handler: orderUpdate, auth: 'user' },
        'order/delete': { handler: orderDelete, auth: 'user' },
        'order/restore': { handler: orderRestore, auth: 'admin' },
        'lock/acquire': { handler: lockAcquire, auth: 'user' },
        'lock/takeover': { handler: lockTakeover, auth: 'user' },
        'lock/heartbeat': { handler: lockHeartbeat, auth: 'user', keepIdle: true },
        'lock/release': { handler: lockRelease, auth: 'user' },
        'dashboard': { handler: dashboard, auth: 'user' },
        'summary': { handler: summaryData, auth: 'user' },
        'summary/detail': { handler: summaryDetail, auth: 'user' },
        'system/maintenance': { handler: systemMaintenance, auth: 'admin' },
        'system/backup': { handler: systemBackup, auth: 'admin' },
        'system/initialize': { handler: systemInitialize, auth: 'admin' },
    };

    // 応答を返す
    function send(res, status, type, content) {
        res.writeHead(status, {
            'Content-Type': `${type}; charset=utf-8`,
            'Cache-Control': 'no-store',
            'X-Content-Type-Options': 'nosniff',
            'Content-Security-Policy': "frame-ancestors 'none'",
        });
        res.end(content);
    }

    // JSONを返す
    function sendJson(res, status, value) {
        send(res, status, 'application/json', JSON.stringify(value));
    }

    // サイズを確認しながら受信データを読む
    async function readBody(req) {
        const chunks = [];
        let size = 0;
        for await (const chunk of req) {
            size += chunk.length;
            if (size > REQUEST_MAX_BYTES) throw appError('INPUT', '送信データが大きすぎます。');
            chunks.push(chunk);
        }
        let body;
        try {
            body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
        } catch {
            throw appError('INPUT', '送信データの形式が正しくありません。');
        }
        if (!body || typeof body !== 'object' || Array.isArray(body)) throw appError('INPUT', '送信データの形式が正しくありません。');
        return body;
    }

    // batからの待機確認と停止を処理する
    function handleControl(req, res, url) {
        if (req.headers['x-adm-control'] !== 'bat') return sendJson(res, 403, { ok: false });
        if (url === '/api/ping' && req.method === 'GET') return sendJson(res, 200, { ok: true, app: APP_NAME, version: APP_VERSION });
        if (url !== '/api/stop' || req.method !== 'POST') return sendJson(res, 404, { ok: false });
        // 応答後に、実行中のDB処理を待って終了する
        res.on('finish', () => dbQueue.then(() => process.exit(0)));
        writeLog(paths.logDir, 'server', 'stop');
        return sendJson(res, 200, { ok: true });
    }

    // 画面からの要求を処理する
    async function handleApi(req, res, name) {
        try {
            if (req.headers.origin !== ORIGIN || req.headers['x-adm-client'] !== 'web') throw appError('FORBIDDEN', '許可されていない要求です。');
            if (!Object.hasOwn(ROUTES, name)) throw appError('INPUT', '受け付けていない操作です。');
            const route = ROUTES[name];
            const body = await readBody(req);
            const context = { token: String(req.headers['x-adm-token'] || '') };
            if (route.auth !== 'none') {
                context.user = await authorize(context.token, route);
                context.session = sessions.get(context.token);
            }
            const data = await route.handler(body, context);
            if (!['auth/status', 'auth/me', 'lock/heartbeat'].includes(name)) writeLog(paths.logDir, name, 'OK');
            sendJson(res, 200, { ok: true, data });
        } catch (err) {
            const code = err.appCode || 'SERVER';
            const state = err.odbcErrors?.[0]?.state || err.code || err.name; // 原因の種類をログに残す
            writeLog(paths.logDir, Object.hasOwn(ROUTES, name) ? name : 'unknown', `${code} ${state}`);
            sendJson(res, 400, { ok: false, code, message: err.appCode ? err.message : 'サーバでエラーが発生しました。ログを確認してください。' });
        }
    }

    // 要求を振り分ける
    function handleRequest(req, res) {
        const url = req.url.split('?')[0];
        if (req.headers.host !== HOST_HEADER) return sendJson(res, 403, { ok: false });
        if (url === '/api/ping' || url === '/api/stop') return handleControl(req, res, url);
        if (req.method === 'POST' && url.startsWith('/api/')) return handleApi(req, res, url.slice(5));
        if (req.method !== 'GET' || !Object.hasOwn(STATIC_FILES, url)) return sendJson(res, 404, { ok: false });
        const [fileName, type] = STATIC_FILES[url];
        return fs.readFile(path.join(__dirname, fileName), (err, content) => {
            if (err) return sendJson(res, 500, { ok: false });
            return send(res, 200, type, content);
        });
    }
    // ***********************************************************************************************************************************************
    // 通信 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // サーバの起動 開始
    // ***********************************************************************************************************************************************
    const server = http.createServer(handleRequest);
    server.requestTimeout = REQUEST_TIMEOUT_MS;
    server.headersTimeout = REQUEST_TIMEOUT_MS;
    server.on('error', (err) => {
        writeLog(paths.logDir, 'server', err.code || 'ERROR');
        process.exit(1);
    });
    server.listen(PORT, HOST, () => writeLog(paths.logDir, 'server', 'start'));
    // ***********************************************************************************************************************************************
    // サーバの起動 終了
    // ***********************************************************************************************************************************************
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// サーバの処理 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 起動の処理 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
async function runLaunch(mode) {
    // ***********************************************************************************************************************************************
    // モジュールと定数 開始
    // ***********************************************************************************************************************************************
    const fs = require('node:fs');
    const path = require('node:path');
    const { spawn } = require('node:child_process');
    const paths = getPaths(mode);
    const JS_NAME = `${APP_NAME}.js`;
    // ***********************************************************************************************************************************************
    // モジュールと定数 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 更新と起動 開始
    // ***********************************************************************************************************************************************
    // 起動中のサーバがあるか確認する
    async function isRunning() {
        try {
            const res = await fetch(`http://${HOST}:${PORT}/api/ping`, { headers: { 'X-ADM-Control': 'bat' }, signal: AbortSignal.timeout(2000) });
            return (await res.json()).app === APP_NAME;
        } catch {
            return false;
        }
    }

    // 原本が新しければ手元へコピーする（JSは最後にコピーする）
    function updateFromSource() {
        const text = fs.readFileSync(path.join(paths.sourceDir, JS_NAME), 'utf8');
        const found = text.match(/const APP_VERSION = '([0-9.]+)'/);
        if (!found || compareVersion(found[1], APP_VERSION) <= 0) return;
        fs.mkdirSync(paths.appDir, { recursive: true });
        for (const name of [`${APP_NAME}.html`, `${APP_NAME}.css`, 'Template.accdb']) {
            fs.copyFileSync(path.join(paths.sourceDir, name), path.join(paths.appDir, name));
        }
        fs.copyFileSync(path.join(paths.sourceDir, JS_NAME), path.join(paths.appDir, JS_NAME));
        writeLog(paths.logDir, 'launch', 'update');
    }

    // 権限を制限してサーバを別プロセスで起動する
    function startServer() {
        const localScript = path.join(paths.appDir, JS_NAME);
        const script = fs.existsSync(localScript) ? localScript : __filename;
        const appDir = path.dirname(script);
        const writeDirs = [paths.dataDir, paths.backupDir, paths.logDir];
        const allow = (flag, dir) => [`${flag}=${dir}`, `${flag}=${dir}${path.sep}*`];
        const args = [
            '--permission', '--allow-net', '--allow-child-process',
            ...[appDir, ...writeDirs].flatMap((dir) => allow('--allow-fs-read', dir)),
            ...writeDirs.flatMap((dir) => allow('--allow-fs-write', dir)),
            script, 'server',
        ];
        if (mode === 'local') args.push('local');
        spawn(process.execPath, args, { cwd: appDir, detached: true, windowsHide: true, stdio: 'ignore' }).unref();
    }
    // ***********************************************************************************************************************************************
    // 更新と起動 終了
    // ***********************************************************************************************************************************************

    // ***********************************************************************************************************************************************
    // 起動の実行 開始
    // ***********************************************************************************************************************************************
    if (await isRunning()) return;
    if (mode !== 'local') {
        try {
            updateFromSource();
        } catch (err) {
            writeLog(paths.logDir, 'launch', `source ${err.code || 'ERROR'}`);
        }
    }
    startServer();
    // ***********************************************************************************************************************************************
    // 起動の実行 終了
    // ***********************************************************************************************************************************************
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 起動の処理 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 動作確認の処理 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
async function runCheck() {
    const path = require('node:path');
    const odbc = psOdbc();
    const conn = await odbc.connect(connectionString(path.join(__dirname, 'Template.accdb')));
    const word = "日本語テスト①髙'";
    const when = new Date(2027, 0, 2, 13, 14, 15);
    try {
        console.log('接続：OK');
        await conn.beginTransaction();
        await conn.query(sql`INSERT INTO T_EditLock (TableName, RecordID, LockToken, UserID, PcName, StartedAt, HeartbeatAt) VALUES ('CHECK', '1', 'x', 'x', ${word}, ${when}, ${when})`);
        const rows = await conn.query("SELECT PcName, StartedAt FROM T_EditLock WHERE TableName = 'CHECK'");
        console.log('日本語：', rows[0].PcName === word ? 'OK' : `NG ${rows[0].PcName}`);
        console.log('日付　：', rows[0].StartedAt);
        await conn.rollback();
        const after = await conn.query("SELECT COUNT(*) AS C FROM T_EditLock WHERE TableName = 'CHECK'");
        console.log('取消　：', Number(after[0].C) === 0 ? 'OK' : 'NG');
        try {
            await conn.query('SELECT SystemID FROM T_System WHERE SystemID = ?', [1]);
            console.log('?の利用：可能');
        } catch (err) {
            console.log('?の利用：不可', err.odbcErrors?.[0]?.state || err.message);
        }
    } finally {
        await conn.close();
    }
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 動作確認の処理 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------

// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 起動処理 開始
// ---------------------------------------------------------------------------------------------------------------------------------------------------
if (typeof window !== 'undefined') {
    runBrowser();
} else {
    const [command, mode, ...rest] = process.argv.slice(2);
    const validMode = (mode === undefined || mode === 'local') && rest.length === 0;
    if (command === 'server' && validMode) {
        runServer(mode);
    } else if (command === 'launch' && validMode) {
        runLaunch(mode).catch((err) => writeLog(getPaths(mode).logDir, 'launch', err.code || 'ERROR'));
    } else if (command === 'check' && mode === undefined) {
        runCheck().catch((err) => console.error(err.odbcErrors || err.message));
    } else {
        console.error('使い方：launch [local] ／ server [local] ／ check');
    }
}
// ---------------------------------------------------------------------------------------------------------------------------------------------------
// 起動処理 終了
// ---------------------------------------------------------------------------------------------------------------------------------------------------
