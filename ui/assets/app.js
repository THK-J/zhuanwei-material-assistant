/* ============================================================
 * 转维材料助手 — 前端逻辑
 * 与后端通过 pywebview js_api 双向通信：
 *   前端 → 后端：window.pywebview.api.<method>(...)
 *   后端 → 前端：window.App.<push method>(...)
 * ============================================================ */

const { createApp, ref, reactive, computed, nextTick, onMounted } = Vue;

// 等待 pywebview 注入 api（页面加载瞬间可能还没就绪）
function whenApiReady(cb) {
  if (window.pywebview && window.pywebview.api) {
    cb(window.pywebview.api);
  } else {
    window.addEventListener('pywebviewready', () => cb(window.pywebview.api));
  }
}

const app = createApp({
  setup() {
    const devices = ref([]);
    const busy = ref(false);
    const statusText = ref('就绪');
    const logs = ref([]);
    const logConsole = ref(null);

    const settings = reactive({ timeout: 10, port: 22, append: false, parallel: 4, browser: 'auto', browserBackground: true, updateRepo: '' });
    const availableBrowsers = ref([]);

    // 自动更新：版本徽章状态 + 更新弹窗
    const updateInfo = reactive({ hasUpdate: false, latest: '', current: '2.6' });
    const updateDialog = reactive({
      show: false, checking: false, updating: false,
      hasUpdate: false, current: '2.6', latest: '', name: '', notes: '',
      repoConfigured: true, error: '', releaseUrl: ''
    });
    const location = reactive({ province: '', city: '', address: '' });

    const progressPercent = ref(0);
    const progressText = ref('');
    const indeterminate = ref(false);

    const checkedCount = computed(() => devices.value.filter(d => d.sel).length);
    const allSelected = computed(() => devices.value.length > 0 && devices.value.every(d => d.sel));
    const recordCount = ref(0);
    // 内存临时档案计数：设备/维保任一有数据即可导出 Excel
    const exportStatus = reactive({ devices: 0, warranty: 0, can_export: false });
    const canExport = computed(() => exportStatus.can_export);
    const manualEsnCount = computed(() => {
      const tokens = warrantyDialog.esnText.toUpperCase().match(/[A-Z0-9]{6,24}/g) || [];
      const set = new Set();
      for (const t of tokens) {
        if (!/\d/.test(t)) continue;
        if (!(/[A-Z]/.test(t) || t.length >= 10)) continue;
        set.add(t);
      }
      return set.size;
    });

    // 弹窗状态
    const deviceDialog = reactive({ show: false, edit: false, id: null, error: '', form: { ip: '', user: '', pwd: '', mode: 'ssh', port: 22 } });
    const sortDialog = reactive({ show: false, key: 'ip', desc: false });
    const projectDialog = reactive({ show: false, title: '请填写项目名称', hint: '设备档案', name: '', resolve: null });
    const warrantyDialog = reactive({ show: false, stage: 'choose', esnText: '', error: '' });
    const captcha = reactive({ show: false, image: '', value: '', batch: 1, total: 1 });
    // 内容预览弹窗（导出 Excel / 配置 / 产品文档共用）
    const previewDialog = reactive({ show: false, title: '', text: '', loading: false, error: '' });

    let api = null;

    // ---------- 后端推送接收 ----------
    window.App = {
      pushLog(msg, tag) {
        const now = new Date();
        const hh = String(now.getHours()).padStart(2, '0');
        const mm = String(now.getMinutes()).padStart(2, '0');
        const ss = String(now.getSeconds()).padStart(2, '0');
        logs.value.push({ time: `${hh}:${mm}:${ss}`, msg: String(msg), tag: tag || 'info' });
        if (logs.value.length > 800) logs.value.splice(0, logs.value.length - 800);
        nextTick(() => {
          if (logConsole.value) logConsole.value.scrollTop = logConsole.value.scrollHeight;
        });
      },
      setDevices(list) {
        devices.value = list || [];
      },
      setBusy(v) {
        busy.value = !!v;
      },
      setStatus(t) {
        statusText.value = t || '就绪';
      },
      setProgress(current, total, label) {
        indeterminate.value = false;
        if (!total || total <= 0) {
          progressPercent.value = 0;
          progressText.value = '';
          return;
        }
        progressPercent.value = Math.round(current * 100 / total);
        progressText.value = label
          ? `${current}/${total} · ${label}`
          : `${current}/${total} (${progressPercent.value}%)`;
      },
      setIndeterminate(label) {
        indeterminate.value = true;
        progressText.value = label || '处理中 ...';
      },
      clearLog() {
        logs.value = [];
      },
      showCaptcha(image, batch, total) {
        captcha.image = image;
        captcha.value = '';
        captcha.batch = batch;
        captcha.total = total;
        captcha.show = true;
        setTimeout(() => {
          const el = document.querySelector('.captcha-input');
          if (el) el.focus();
        }, 50);
      },
      hideCaptcha() {
        captcha.show = false;
      },
      setRecordCount(n) {
        recordCount.value = n;
      },
      setExportStatus(s) {
        if (!s) return;
        exportStatus.devices = s.devices || 0;
        exportStatus.warranty = s.warranty || 0;
        exportStatus.can_export = !!s.can_export;
      },
    };

    // ---------- 通用 API 调用 ----------
    function callApi(name, ...args) {
      if (!api) return;
      return api[name](...args).catch(err => {
        window.App.pushLog(`调用失败 ${name}: ${err}`, 'err');
      });
    }

    // ---------- 设备增删改 ----------
    function defaultPortFor(mode) {
      if (mode === 'telnet') return settings.port === 22 ? 23 : settings.port;
      return settings.port === 23 ? 22 : settings.port;
    }
    function onModeChange() {
      const f = deviceDialog.form;
      // 端口还是旧模式的默认值时，自动切到新模式默认端口；用户手改过则保留
      const other = f.mode === 'telnet' ? 'ssh' : 'telnet';
      if (f.port === defaultPortFor(other)) f.port = defaultPortFor(f.mode);
    }
    function openAddDialog() {
      deviceDialog.edit = false;
      deviceDialog.id = null;
      deviceDialog.error = '';
      deviceDialog.form = { ip: '', user: '', pwd: '', mode: 'ssh', port: defaultPortFor('ssh') };
      deviceDialog.show = true;
    }
    function openEditDialog(dev) {
      deviceDialog.edit = true;
      deviceDialog.id = dev.id;
      deviceDialog.error = '';
      deviceDialog.form = {
        ip: dev.ip, user: dev.user, pwd: dev.pwd,
        mode: dev.mode || 'ssh', port: dev.port || defaultPortFor(dev.mode || 'ssh'),
      };
      deviceDialog.show = true;
    }
    function submitDevice() {
      const f = deviceDialog.form;
      if (!f.ip || !f.user || !f.pwd) {
        deviceDialog.error = 'IP、账号名、密码均为必填';
        return;
      }
      if (deviceDialog.edit) {
        callApi('update_device', deviceDialog.id, { ...f });
      } else {
        callApi('add_device', f.ip, f.user, f.pwd, f.port, f.mode);
      }
      deviceDialog.show = false;
    }
    function removeDevice(dev) {
      callApi('delete_devices', [dev.id]);
    }
    function exportProductDocs() {
      callApi('export_product_docs');
    }
    function updateDevice(dev) {
      callApi('update_device', dev.id, { sel: dev.sel });
    }
    function toggleSelectAll(e) {
      callApi('set_all_selected', e.target.checked);
    }
    function submitSort() {
      callApi('sort_devices', sortDialog.key, sortDialog.desc);
      sortDialog.show = false;
    }

    // ---------- 位置信息 ----------
    function syncLocation() {
      callApi('set_location', location.province, location.city, location.address);
    }
    function watchSettings() {
      callApi('set_settings', settings.timeout, settings.port, settings.append, settings.parallel);
    }
    function onBrowserChange() {
      callApiAsync('set_browser', settings.browser, settings.browserBackground).then(r => {
        if (r && r.ok) window.App.pushLog(
          `维保浏览器已设为：${settings.browser}（${settings.browserBackground ? '后台运行' : '显示窗口'}）`, 'ok');
      });
    }

    // ---------- 自动更新 ----------
    function applyUpdateInfo(info) {
      if (!info) return;
      updateInfo.current = info.current || updateInfo.current;
      if (info.repo_configured === false) return; // 未配置时不要清掉既有提示
      updateInfo.hasUpdate = !!info.has_update;
      updateInfo.latest = info.latest || '';
    }

    function checkUpdate(silent = false) {
      if (!api) return Promise.resolve(null);
      if (!silent) {
        updateDialog.show = true;
        updateDialog.checking = true;
        updateDialog.error = '';
      }
      return api.check_update().then(info => {
        updateDialog.checking = false;
        if (!info) return null;
        applyUpdateInfo(info);
        if (!silent) {
          updateDialog.hasUpdate = !!info.has_update;
          updateDialog.current = info.current || updateInfo.current;
          updateDialog.latest = info.latest || '';
          updateDialog.name = info.name || '';
          updateDialog.notes = info.notes || '';
          updateDialog.repoConfigured = info.repo_configured !== false;
          updateDialog.releaseUrl = info.release_url || '';
          updateDialog.error = info.ok ? '' : (info.reason || '检查失败，请稍后重试');
        }
        return info;
      }).catch(err => {
        updateDialog.checking = false;
        updateDialog.error = String(err || '检查失败');
        return null;
      });
    }

    function openUpdateDialog() {
      updateDialog.show = true;
      checkUpdate(false);
    }

    function doUpdate() {
      if (updateDialog.updating) return;
      updateDialog.updating = true;
      updateDialog.error = '';
      window.App.pushLog('正在下载最新版本，请稍候 ...', 'info');
      callApiAsync('apply_update').then(r => {
        updateDialog.updating = false;
        if (!r || !r.ok) {
          updateDialog.error = (r && r.error) || '更新失败，请稍后重试';
          window.App.pushLog(`更新失败：${updateDialog.error}`, 'err');
          return;
        }
        updateDialog.show = false;
        window.App.pushLog(r.message || '更新已开始，程序即将重启', 'ok');
      });
    }

    function onRepoChange() {
      callApiAsync('set_update_repo', settings.updateRepo).then(r => {
        if (r && r.ok) {
          window.App.pushLog(`更新源已设为：${r.repo || '未设置'}`, 'ok');
          checkUpdate(true);
        }
      });
    }

    // ---------- 文件对话框（后端封装 pywebview 原生对话框）----------
    function callApiAsync(name, ...args) {
      if (!api) return Promise.resolve(null);
      return api[name](...args).catch(err => {
        window.App.pushLog(`调用失败 ${name}: ${err}`, 'err');
        return null;
      });
    }
    function openFileDialog(type, filename) {
      if (type === 'dir') return callApiAsync('pick_folder');
      if (type === 'xls') return callApiAsync('pick_file', false, ['Excel 97-2003 (*.xls)', '所有文件 (*.*)']);
      if (type === 'save') return callApiAsync('save_file', ['Excel 工作簿 (*.xlsx)', '所有文件 (*.*)'], filename || '');
      return callApiAsync('pick_file', false, ['Excel 工作簿 (*.xlsx;*.xlsm)', '所有文件 (*.*)']);
    }

    function importBatch() {
      openFileDialog('xlsx').then(path => {
        if (path) callApi('import_batch_from_path', path);
      });
    }
    function downloadTemplate() {
      openFileDialog('save', '批量设备IP登录模版.xlsx').then(path => {
        if (path) callApi('download_template', path);
      });
    }
    function importWarranty() {
      // 优先自动读取下载目录里最新的 ivyborg（含 ivyborg(1).xls 等重名文件）
      callApiAsync('auto_import_warranty').then(r => {
        if (r && r.ok) return;  // 自动读取成功
        // 回退：让用户手动选择文件
        openFileDialog('xls').then(path => {
          if (path) callApi('import_warranty_from_path', path);
        });
      });
    }

    // ---------- 采集维保：自动 / 手工 ESN ----------
    function openWarrantyDialog() {
      warrantyDialog.show = true;
      warrantyDialog.stage = 'choose';
      warrantyDialog.esnText = '';
      warrantyDialog.error = '';
    }
    function chooseAutoWarranty() {
      warrantyDialog.show = false;
      callApi('query_warranty');
    }
    function chooseManualWarranty() {
      warrantyDialog.stage = 'manual';
      warrantyDialog.error = '';
    }
    function submitManualWarranty() {
      if (!manualEsnCount.value) {
        warrantyDialog.error = '请粘贴 ESN 号（字母数字组合，至少 6 位）';
        return;
      }
      warrantyDialog.show = false;
      callApi('query_warranty_manual', warrantyDialog.esnText);
    }

    // ---------- 导出配置 / Excel ----------
    function askProject(title, hint) {
      return new Promise(resolve => {
        projectDialog.title = title;
        projectDialog.hint = hint;
        projectDialog.name = '';
        projectDialog.show = true;
        projectDialog.resolve = resolve;
      });
    }
    function submitProject() {
      if (!projectDialog.name) { window.App.pushLog('项目名称不能为空', 'err'); return; }
      projectDialog.show = false;
      callApi('set_project_name', projectDialog.name);
      if (projectDialog.resolve) projectDialog.resolve(projectDialog.name);
    }
    function exportConfig() {
      askProject('配置文件 · 项目名称', '配置文件').then(name => {
        if (!name) return;
        openFileDialog('dir').then(dir => {
          callApi('export_config', dir || '', name);
        });
      });
    }
    function saveExcel() {
      // 无设备记录（只查了 ESN/维保）时先提醒：设备信息表将为空
      if (!exportStatus.devices) {
        window.App.pushLog('⚠️ 当前没有设备采集记录，导出的「设备信息」表为空（仅含维保信息）', 'warn');
        if (!window.confirm('当前没有设备采集记录，导出的设备档案「设备信息」表将为空。\n\n如果你只手工查询了 ESN / 导入了维保表，这是正常的。\n\n是否继续导出？')) return;
      }
      askProject('设备档案 · 项目名称', '设备档案').then(name => {
        if (!name) return;
        // 默认文件名带上项目名称，与弹窗提示「XX项目-设备档案」一致
        const label = name.includes('项目') ? name : `${name}项目`;
        openFileDialog('save', `${label}-设备档案.xlsx`).then(path => {
          if (path) callApi('save_excel', path, name,
            location.province, location.city, location.address);
        });
      });
    }

    // ---------- 内容预览 ----------
    function preview(kind) {
      previewDialog.show = true;
      previewDialog.title = '预览';
      previewDialog.text = '';
      previewDialog.error = '';
      previewDialog.loading = true;
      const apiName = { excel: 'preview_excel', config: 'preview_config', product_docs: 'preview_product_docs' }[kind];
      callApiAsync(apiName).then(r => {
        previewDialog.loading = false;
        if (!r || !r.ok) {
          previewDialog.error = (r && r.error) || '暂无可预览内容';
          return;
        }
        previewDialog.title = r.title || '预览';
        previewDialog.text = r.text || '';
      }).catch(e => {
        previewDialog.loading = false;
        previewDialog.error = '预览失败：' + e;
      });
    }

    // ---------- 验证码 ----------
    function submitCaptcha() {
      callApi('submit_captcha', captcha.value);
      captcha.show = false;
    }
    function submitCaptchaSkip() {
      callApi('submit_captcha', '');
      captcha.show = false;
    }

    // ---------- 初始化 ----------
    onMounted(() => {
      whenApiReady((a) => {
        api = a;

        api.load_state().then(state => {
          window.App.setDevices(state.devices || []);
          if (!state.template_ok) window.App.pushLog('警告：设备档案模板缺失', 'err');
          callApi('set_settings', settings.timeout, settings.port, settings.append, settings.parallel);
          callApi('set_location', location.province, location.city, location.address);
          if (state.parallel) settings.parallel = state.parallel;
          if (state.browser) {
            settings.browser = state.browser.current || 'auto';
            settings.browserBackground = state.browser.background !== false;
            availableBrowsers.value = state.browser.available || [];
          }
          if (state.update) {
            settings.updateRepo = state.update.repo || '';
            updateInfo.current = state.update.current || updateInfo.current;
            updateDialog.current = updateInfo.current;
          }
          if (state.export_status) window.App.setExportStatus(state.export_status);
          // 启动后静默检查更新（联网状态下自动进行，失败不影响使用）
          setTimeout(() => checkUpdate(true), 1500);
        });

        // 定时刷新采集记录数（后端无直接推送，用一个轻量轮询）
        setInterval(() => {
          api.get_record_count ? api.get_record_count().then(n => recordCount.value = n) : null;
        }, 2000);
      });
    });

    return {
      devices, busy, statusText, logs, logConsole,
      settings, availableBrowsers, onBrowserChange,
      updateInfo, updateDialog, checkUpdate, openUpdateDialog, doUpdate, onRepoChange,
      location, progressPercent, progressText, indeterminate,
      checkedCount, allSelected, recordCount, exportStatus, canExport, previewDialog, preview,
      deviceDialog, sortDialog, projectDialog, captcha, onModeChange,
      warrantyDialog, manualEsnCount, openWarrantyDialog,
      chooseAutoWarranty, chooseManualWarranty, submitManualWarranty,
      callApi, openAddDialog, openEditDialog, submitDevice, removeDevice, exportProductDocs,
      updateDevice, toggleSelectAll, submitSort, syncLocation, watchSettings,
      importBatch, downloadTemplate, importWarranty,
      exportConfig, saveExcel, submitProject, submitCaptcha, submitCaptchaSkip,
    };
  }
});

app.mount('#app');
