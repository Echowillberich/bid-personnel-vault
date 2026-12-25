/* 投标人员资料离线核验、地区建库与标书套打系统 — 纯离线前端控制器 */

const state = {
  overview: null,
  regions: [],
  dictionaries: { major_categories: {}, equiv_certs: {} },
  supportedFields: [],
  currentTemplatePath: "",
  currentTemplateConfig: null,
  currentRoles: [
    {
      role_name: "项目经理",
      headcount: 1,
      min_education: "本科",
      require_full_time: true,
      require_degree: false,
      allowed_majors: ["计算机类"],
      min_work_years: 8,
      min_cert_years: 0,
      required_certs: ["高级工程师（信息/IT等效）"],
      required_docs: ["ID_CARD", "DIPLOMA", "CERT", "CONTRACT", "SOCIAL_SECURITY"],
    },
  ],
  currentProjectId: null,
  currentProject: null,
  matchData: null,
  selectedMap: {}, // key: `${role_id}_${person_id}` -> { role_id, person_id, match_status }

  // Step 3 Workbench state
  batchId: null,
  batchItems: [],
  activeItemIdx: 0,
  activeAttIdx: 0,
  viewerPage: 1,
  viewerTotalPages: 1,
  viewerZoom: 1.0,
  viewerRotate: 0,

  // Library state
  libRegionId: null,
};

const DOC_LABELS = {
  ID_CARD: "身份证",
  ID_FRONT: "身份证正面",
  ID_BACK: "身份证反面",
  DIPLOMA: "毕业证/学历",
  DEGREE: "学位证",
  CHSI: "学信网证明",
  CONTRACT: "劳动合同",
  CERT: "职称/资格证",
  SOCIAL_SECURITY: "社保证明(临时)",
};

function showToast(msg, type = "info") {
  const box = document.getElementById("toast-container");
  const el = document.createElement("div");
  el.className = `toast ${type}`;
  el.textContent = msg;
  box.appendChild(el);
  setTimeout(() => el.remove(), 4200);
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, options);
  if (!res.ok) {
    let detail = `请求失败 (${res.status})`;
    try {
      const errJson = await res.json();
      detail = errJson.detail || detail;
    } catch (_) {}
    throw new Error(detail);
  }
  return res.json();
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function openModal(title, htmlContent) {
  document.getElementById("modal-title").textContent = title;
  document.getElementById("modal-body").innerHTML = htmlContent;
  document.getElementById("common-modal").classList.add("open");
}

function closeModal() {
  document.getElementById("common-modal").classList.remove("open");
}

/* ==================== NAVIGATION & STEPPER ==================== */
function switchMainView(viewName) {
  document.querySelectorAll(".nav-tab").forEach((b) => {
    b.classList.toggle("active", b.dataset.view === viewName);
  });
  document.querySelectorAll(".view-panel").forEach((p) => {
    p.classList.toggle("active", p.id === `view-${viewName}`);
  });
  if (viewName === "library") loadMasterLibrary();
  if (viewName === "dicts") loadDictionariesView();
  if (viewName === "settings") renderSettingsView();
}

function switchWorkflowStep(stepNo) {
  const s = String(stepNo);
  document.querySelectorAll(".step-card").forEach((c) => {
    c.classList.toggle("active", c.dataset.step === s);
  });
  document.querySelectorAll(".substep-pane").forEach((p) => {
    p.classList.toggle("active", p.id === `substep-${s}`);
  });
  if (s === "4") renderStep4Roster();
}

/* ==================== INITIALIZATION ==================== */
async function bootstrap() {
  try {
    const ov = await apiFetch("/api/overview");
    state.overview = ov;
    state.regions = ov.regions || [];
    state.supportedFields = ov.supported_template_fields || [];
    state.dictionaries = await apiFetch("/api/dictionaries");

    populateRegionDropdowns();
    renderRolesEditor();
  } catch (err) {
    showToast(err.message, "error");
  }
}

function populateRegionDropdowns() {
  const projSel = document.getElementById("proj-region-filter");
  const batchSel = document.getElementById("batch-default-region");
  const wbSel = document.getElementById("wb-region");

  projSel.innerHTML = `<option value="">不限地区（总/分公司均可）</option>` +
    state.regions.map((r) => `<option value="${r.id}">${escapeHtml(r.region_name)}（${escapeHtml(r.entity_full_name)}）</option>`).join("");

  const regOpts = state.regions
    .map((r) => `<option value="${r.id}">${escapeHtml(r.region_name)}</option>`)
    .join("");
  batchSel.innerHTML = regOpts;
  wbSel.innerHTML = regOpts;
}

/* ==================== STEP 1: TEMPLATE & PROJECT RULES ==================== */
function renderTemplateAnalysis(cfg) {
  state.currentTemplateConfig = cfg;
  state.currentTemplatePath = cfg.template_path || "";
  const box = document.getElementById("tpl-analysis-box");
  const dz = document.getElementById("tpl-dropzone");
  const dzTitle = document.getElementById("tpl-dropzone-title");
  const dzHint = document.getElementById("tpl-dropzone-hint");
  if (dz && cfg.template_filename) {
    dz.classList.add("is-loaded");
    if (dzTitle) dzTitle.textContent = `已加载模板：${cfg.template_filename}`;
    if (dzHint) dzHint.textContent = "点击或拖入新的 .docx 文件即可替换当前模板";
  }

  const fieldOpts = (selectedKey) =>
    `<option value="">-- 不填充 --</option>` +
    state.supportedFields
      .map((f) => `<option value="${f.key}" ${f.key === selectedKey ? "selected" : ""}>${escapeHtml(f.label)} (${f.key})</option>`)
      .join("");

  const sumHtml = cfg.has_summary_table
    ? `<div style="margin-bottom:10px;"><span class="badge badge-ok">已识别《拟投入人员汇总表》</span> 列头：${cfg.summary_table.columns
        .map((c) => `<code>${escapeHtml(c.header_text)}</code>`)
        .join(" · ")}</div>`
    : `<div style="margin-bottom:10px;"><span class="badge badge-neutral">无汇总表（仅单人简历表）</span></div>`;

  let mappingRows = "";
  if (cfg.has_resume_table) {
    mappingRows = cfg.resume_table.mappings
      .map(
        (m, idx) => `
      <tr>
        <td><code>${escapeHtml(m.label_text)}</code></td>
        <td>
          <select data-map-idx="${idx}" class="tpl-field-map-select" style="padding:3px 6px; font-size:12.5px;">
            ${fieldOpts(m.field_key)}
          </select>
        </td>
      </tr>`
      )
      .join("");
  }

  const subHeadingsHtml = (cfg.attachment_headings || [])
    .map(
      (ah) =>
        `<span class="badge badge-ok">${escapeHtml(ah.number_prefix)} ${escapeHtml(ah.title_text)} → ${DOC_LABELS[ah.doc_category] || ah.doc_category}</span>`
    )
    .join(" ");

  const blankZones = cfg.has_resume_table
    ? (cfg.resume_table.leave_blank_zones || []).join("、")
    : "工作履历与项目业绩栏";

  box.innerHTML = `
    <div class="role-box tpl-result-card">
      ${sumHtml}
      <div style="margin-bottom:8px;">
        <strong>识别到的附图章节（自动按 1.1→1.2 递增并驱动本次必交资料）：</strong>
        <div style="margin-top:6px; display:flex; flex-wrap:wrap; gap:6px;">${subHeadingsHtml || '<span class="badge badge-warn">未检测到编号小标题</span>'}</div>
      </div>
      <div style="margin-bottom:8px; font-size:12px; color:var(--ok-text);">
        <strong>留白保护区：</strong>${escapeHtml(blankZones)}（套打时保持空白，交由您自行撰写履历）
      </div>
      ${
        cfg.has_resume_table
          ? `<details class="tpl-details">
              <summary>查看/微调简历表客观单元格映射（共 ${cfg.resume_table.mappings.length} 项）</summary>
              <table class="data-table" style="margin-top:10px;">
                <thead><tr><th>Word 表格原表头</th><th>绑定人员库客观字段</th></tr></thead>
                <tbody>${mappingRows}</tbody>
              </table>
            </details>`
          : ""
      }
    </div>
  `;

  box.querySelectorAll(".tpl-field-map-select").forEach((sel) => {
    sel.addEventListener("change", (e) => {
      const i = Number(e.target.dataset.mapIdx);
      state.currentTemplateConfig.resume_table.mappings[i].field_key = e.target.value;
    });
  });

  // Sync template-driven required_docs to all current roles!
  if (cfg.derived_required_docs && cfg.derived_required_docs.length) {
    state.currentRoles.forEach((r) => {
      r.required_docs = [...cfg.derived_required_docs];
    });
    renderRolesEditor();
    showToast("已按 Word 模板小标题自动同步本次必交材料清单", "success");
  }
}

function renderRolesEditor() {
  const container = document.getElementById("project-roles-container");
  const allDocKeys = ["ID_CARD", "DIPLOMA", "DEGREE", "CERT", "CONTRACT", "SOCIAL_SECURITY"];

  container.innerHTML = state.currentRoles
    .map((r, idx) => {
      const docChecks = allDocKeys
        .map(
          (dk) => `
        <label style="display:inline-flex; align-items:center; gap:4px; margin-right:12px; font-size:12.5px;">
          <input type="checkbox" data-role-idx="${idx}" data-doc-key="${dk}" class="role-doc-chk" ${(r.required_docs || []).includes(dk) ? "checked" : ""} />
          ${DOC_LABELS[dk]}
        </label>`
        )
        .join("");

      return `
      <div class="role-box">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
          <strong>岗位 #${idx + 1}</strong>
          ${
            state.currentRoles.length > 1
              ? `<button class="btn btn-sm btn-danger-outline" onclick="removeRoleRow(${idx})">删除岗位</button>`
              : ""
          }
        </div>
        <div class="form-grid" style="margin-bottom:10px;">
          <div class="field-group">
            <label>岗位名称</label>
            <input type="text" value="${escapeHtml(r.role_name)}" onchange="updateRoleField(${idx}, 'role_name', this.value)" />
          </div>
          <div class="field-group">
            <label>需求人数</label>
            <input type="number" min="1" value="${r.headcount}" onchange="updateRoleField(${idx}, 'headcount', Number(this.value))" />
          </div>
          <div class="field-group">
            <label>最低学历 &amp; 全日制</label>
            <div style="display:flex; gap:8px; align-items:center;">
              <select onchange="updateRoleField(${idx}, 'min_education', this.value)">
                ${["不限", "专科", "本科", "硕士", "博士"]
                  .map((ed) => `<option value="${ed}" ${r.min_education === ed ? "selected" : ""}>${ed}</option>`)
                  .join("")}
              </select>
              <label style="white-space:nowrap; font-size:12.5px;">
                <input type="checkbox" ${r.require_full_time ? "checked" : ""} onchange="updateRoleField(${idx}, 'require_full_time', this.checked)" /> 全日制
              </label>
            </div>
          </div>
          <div class="field-group">
            <label>毕业至今总年限下限（年）</label>
            <input type="number" min="0" step="0.5" value="${r.min_work_years}" onchange="updateRoleField(${idx}, 'min_work_years', Number(this.value))" />
          </div>
          <div class="field-group">
            <label>允许专业（可填词典大类名，逗号分隔）</label>
            <input type="text" value="${escapeHtml((r.allowed_majors || []).join(', '))}" placeholder="如：计算机类" onchange="updateRoleArrayField(${idx}, 'allowed_majors', this.value)" />
          </div>
          <div class="field-group">
            <label>职称/资格证书要求（支持等效词典或“A或B”）</label>
            <input type="text" value="${escapeHtml((r.required_certs || []).join(', '))}" placeholder="如：高级工程师（信息/IT等效）" onchange="updateRoleArrayField(${idx}, 'required_certs', this.value)" />
          </div>
        </div>
        <div style="font-size:12.5px; color:var(--text-secondary);">
          <strong>本次必交与导出材料（由模板反向驱动，可按需增删）：</strong>
          <span style="margin-left:6px;">${docChecks}</span>
        </div>
      </div>`;
    })
    .join("");

  container.querySelectorAll(".role-doc-chk").forEach((chk) => {
    chk.addEventListener("change", (e) => {
      const rIdx = Number(e.target.dataset.roleIdx);
      const dk = e.target.dataset.docKey;
      const set = new Set(state.currentRoles[rIdx].required_docs || []);
      if (e.target.checked) set.add(dk);
      else set.delete(dk);
      state.currentRoles[rIdx].required_docs = Array.from(set);
    });
  });
}

window.updateRoleField = function (idx, key, val) {
  state.currentRoles[idx][key] = val;
};

window.updateRoleArrayField = function (idx, key, rawStr) {
  state.currentRoles[idx][key] = rawStr
    .split(/[,，]/)
    .map((s) => s.trim())
    .filter(Boolean);
};

window.removeRoleRow = function (idx) {
  state.currentRoles.splice(idx, 1);
  renderRolesEditor();
};

/* ==================== STEP 2: MASTER LIBRARY PRIORITY MATCHING ==================== */
async function saveProjectAndMatch() {
  try {
    const regVal = document.getElementById("proj-region-filter").value;
    const regObj = state.regions.find((r) => String(r.id) === String(regVal));
    const payload = {
      id: state.currentProjectId,
      project_name: document.getElementById("proj-name").value.trim() || "未命名投标项目",
      benchmark_date: document.getElementById("proj-benchmark-date").value,
      validity_mode: document.getElementById("proj-validity-mode").value,
      validity_buffer_months: Number(document.getElementById("proj-buffer-months").value || 0),
      service_end_date: document.getElementById("proj-service-end").value || "",
      required_region_id: regVal ? Number(regVal) : null,
      required_entity_name: regObj ? regObj.entity_full_name : "",
      template_path: state.currentTemplatePath,
      template_config: state.currentTemplateConfig || {},
      raw_requirements_text: document.getElementById("proj-raw-req").value,
      roles: state.currentRoles,
    };

    const saved = await apiFetch("/api/projects", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    state.currentProjectId = saved.id;
    state.currentProject = saved;

    await runLibraryMatch();
    switchWorkflowStep(2);
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function runLibraryMatch() {
  if (!state.currentProjectId) return;
  const res = await apiFetch(`/api/projects/${state.currentProjectId}/match-library`, {
    method: "POST",
  });
  state.matchData = res;
  state.currentProject = res.project;

  // Populate existing selections or auto-preselect qualified people up to headcount
  state.selectedMap = {};
  (res.project.selected_candidates || []).forEach((sc) => {
    state.selectedMap[`${sc.role_id}_${sc.person_id}`] = {
      role_id: sc.role_id,
      person_id: sc.person_id,
      match_status: sc.match_status,
    };
  });

  if (Object.keys(state.selectedMap).length === 0) {
    const usedPersonIds = new Set();
    res.role_matches.forEach((rm) => {
      let picked = 0;
      for (const fq of rm.fully_qualified) {
        if (picked >= rm.role.headcount) break;
        if (!usedPersonIds.has(fq.person.id)) {
          usedPersonIds.add(fq.person.id);
          state.selectedMap[`${rm.role.id}_${fq.person.id}`] = {
            role_id: rm.role.id,
            person_id: fq.person.id,
            match_status: "QUALIFIED",
          };
          picked++;
        }
      }
    });
  }

  renderLibraryMatchResults();
  populateWorkbenchRoleSelect();
}

function renderLibraryMatchResults() {
  if (!state.matchData) return;
  const proj = state.matchData.project;
  document.getElementById("step2-proj-title").textContent = `${proj.project_name} — 主库匹配结果（基准日：${proj.benchmark_date}）`;

  const container = document.getElementById("library-match-results");
  container.innerHTML = state.matchData.role_matches
    .map((rm) => {
      const role = rm.role;
      const selectedForRole = Object.values(state.selectedMap).filter((x) => x.role_id === role.id).length;
      const enough = selectedForRole >= role.headcount;

      const fqRows = rm.fully_qualified
        .map(({ person, verification }) => {
          const key = `${role.id}_${person.id}`;
          const checked = Boolean(state.selectedMap[key]);
          const edu = (person.educations && person.educations[0]) || {};
          const certs = (person.certificates || []).map((c) => c.cert_name).join("、") || "无";
          return `
          <tr>
            <td><input type="checkbox" ${checked ? "checked" : ""} onchange="toggleCandidateSelect(${role.id}, ${person.id}, 'QUALIFIED', this.checked)" /></td>
            <td><strong>${escapeHtml(person.name)}</strong></td>
            <td><span class="badge badge-neutral">${escapeHtml(person.region_name)}</span></td>
            <td>${escapeHtml(edu.edu_level || "")} · ${escapeHtml(edu.major_raw || "")}</td>
            <td>${verification.total_work_years.toFixed(1)} 年</td>
            <td>${escapeHtml(certs)}</td>
            <td><span class="badge badge-ok">完全满足 · 直接可用</span></td>
          </tr>`;
        })
        .join("");

      const missRows = rm.missing_docs_only
        .map(({ person, verification }) => {
          const key = `${role.id}_${person.id}`;
          const checked = Boolean(state.selectedMap[key]);
          const edu = (person.educations && person.educations[0]) || {};
          const certs = (person.certificates || []).map((c) => c.cert_name).join("、") || "无";
          const missTxt = verification.missing_docs.join("、");
          return `
          <tr>
            <td><input type="checkbox" ${checked ? "checked" : ""} onchange="toggleCandidateSelect(${role.id}, ${person.id}, 'MISSING_DOCS', this.checked)" /></td>
            <td><strong>${escapeHtml(person.name)}</strong></td>
            <td><span class="badge badge-neutral">${escapeHtml(person.region_name)}</span></td>
            <td>${escapeHtml(edu.edu_level || "")} · ${escapeHtml(edu.major_raw || "")}</td>
            <td>${verification.total_work_years.toFixed(1)} 年</td>
            <td>${escapeHtml(certs)}</td>
            <td><span class="badge badge-warn">资格达标 · 缺：${escapeHtml(missTxt)}</span></td>
          </tr>`;
        })
        .join("");

      return `
      <div class="role-box" style="background:#ffffff; margin-bottom:14px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
          <div>
            <strong style="font-size:14.5px;">岗位：${escapeHtml(role.role_name)}</strong>
            <span style="margin-left:10px; font-size:12.5px; color:var(--text-muted);">
              要求：${escapeHtml(role.min_education)}${role.require_full_time ? "(全日制)" : ""} · ${(role.allowed_majors || []).join("/") || "不限专业"} · ≥${role.min_work_years}年 · ${(role.required_certs || []).join("/") || "不限证书"}
            </span>
          </div>
          <span class="badge ${enough ? "badge-ok" : "badge-warn"}">已选 ${selectedForRole} / 需 ${role.headcount} 人</span>
        </div>

        <table class="data-table">
          <thead>
            <tr>
              <th style="width:48px;">选用</th>
              <th>姓名</th>
              <th>所属地区/分公司</th>
              <th>学历与专业</th>
              <th>毕业总年限</th>
              <th>持有证书</th>
              <th>核验状态</th>
            </tr>
          </thead>
          <tbody>
            ${
              fqRows || missRows
                ? fqRows + missRows
                : `<tr><td colspan="7" style="text-align:center; color:var(--text-muted); padding:16px;">主库暂无符合该岗位的人员，请点击右上角【去第 3 步筛选新资料入库】</td></tr>`
            }
          </tbody>
        </table>
      </div>`;
    })
    .join("");
}

window.toggleCandidateSelect = function (roleId, personId, status, checked) {
  const key = `${roleId}_${personId}`;
  if (checked) {
    // Ensure same person isn't assigned to two roles simultaneously
    Object.keys(state.selectedMap).forEach((k) => {
      if (state.selectedMap[k].person_id === personId) delete state.selectedMap[k];
    });
    state.selectedMap[key] = { role_id: roleId, person_id: personId, match_status: status };
  } else {
    delete state.selectedMap[key];
  }
  renderLibraryMatchResults();
};

async function confirmSelectionAndGotoStep4() {
  if (!state.currentProjectId) {
    showToast("请先在第 1 步保存项目规则", "error");
    return;
  }
  const selections = Object.values(state.selectedMap);
  if (selections.length === 0) {
    showToast("请至少勾选 1 名拟派人员", "error");
    return;
  }
  try {
    const updatedProj = await apiFetch(`/api/projects/${state.currentProjectId}/select-candidates`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ selections }),
    });
    state.currentProject = updatedProj;
    switchWorkflowStep(4);
  } catch (err) {
    showToast(err.message, "error");
  }
}

/* ==================== STEP 3: BATCH SCAN & SPLIT-SCREEN WORKBENCH ==================== */
function populateWorkbenchRoleSelect() {
  const sel = document.getElementById("wb-assign-role");
  const roles = (state.currentProject && state.currentProject.roles) || [];
  sel.innerHTML =
    `<option value="">仅入主库（不分配岗位）</option>` +
    roles.map((r) => `<option value="${r.id}">${escapeHtml(r.role_name)}</option>`).join("");
}

function loadBatchIntoWorkbench(res) {
  state.batchId = res.batch_id;
  state.batchItems = res.items || [];
  state.activeItemIdx = 0;
  document.getElementById("workbench-container").style.display = "block";
  document.getElementById("btn-export-issues-xlsx").style.display = "inline-flex";
  populateWorkbenchRoleSelect();
  renderWorkbenchTabs();
  renderActiveWorkbenchItem();
  showToast(`已完成离线扫描：共 ${res.total_scanned} 人，达标 ${res.qualified_count} 人，拦截 ${res.disqualified_count} 人`, "success");
}

function renderWorkbenchTabs() {
  const tabsEl = document.getElementById("batch-candidate-tabs");
  tabsEl.innerHTML = state.batchItems
    .map((item, idx) => {
      const st = item.verification?.overall_status || "QUALIFIED";
      const hasDiff = (item.hr_discrepancies || []).length > 0;
      let pill = `<span class="badge badge-ok">合格</span>`;
      if (item.admitted) pill = `<span class="badge badge-ok">已入主库</span>`;
      else if (st === "DISQUALIFIED") pill = `<span class="badge badge-err">硬性拦截</span>`;
      else if (st === "MISSING_DOCS") pill = `<span class="badge badge-warn">缺必交件</span>`;
      else if (hasDiff) pill = `<span class="badge badge-warn">已揪出原信息${item.hr_discrepancies.length}处错</span>`;

      return `<button class="cand-tab ${idx === state.activeItemIdx ? "active" : ""}" onclick="selectWorkbenchCandidate(${idx})">
        <span>${escapeHtml(item.name || item.folder_name)}</span>
        ${pill}
      </button>`;
    })
    .join("");
}

window.selectWorkbenchCandidate = function (idx) {
  state.activeItemIdx = idx;
  state.activeAttIdx = 0;
  state.viewerPage = 1;
  state.viewerZoom = 1.0;
  state.viewerRotate = 0;
  renderWorkbenchTabs();
  renderActiveWorkbenchItem();
};

function renderActiveWorkbenchItem() {
  const item = state.batchItems[state.activeItemIdx];
  if (!item) return;

  const ver = item.verification || {};
  document.getElementById("wb-person-header").textContent = `${item.name}（来源目录：${item.folder_name}）`;

  const badgeEl = document.getElementById("wb-overall-badge");
  const stMap = {
    QUALIFIED: ["全部核验通过 · 可入主库", "badge-ok"],
    NEEDS_CONFIRM: ["待人工勾选确认签章", "badge-warn"],
    MISSING_DOCS: ["缺本次必交材料 · 暂禁入库", "badge-warn"],
    DISQUALIFIED: ["硬性条件不达标 · 已拦截禁入主库", "badge-err"],
  };
  const [stTxt, stCls] = item.admitted
    ? ["已合格存入主人员库", "badge-ok"]
    : stMap[ver.overall_status] || ["待复核", "badge-neutral"];
  badgeEl.textContent = stTxt;
  badgeEl.className = `badge ${stCls}`;

  // HR Discrepancies banner
  const diffBox = document.getElementById("wb-hr-diff-box");
  if (item.hr_discrepancies && item.hr_discrepancies.length > 0) {
    diffBox.style.display = "block";
    diffBox.innerHTML =
      `<strong>发现公司原始花名册存在 ${item.hr_discrepancies.length} 处信息错误（已自动按下方证书原件纠错提取）：</strong><ul style="margin:6px 0 0 18px; padding:0;">` +
      item.hr_discrepancies
        .map(
          (d) =>
            `<li><strong>${escapeHtml(d.field)}</strong>：原始提供为 <del>${escapeHtml(d.hr_value)}</del> → 原件核实为 <strong>${escapeHtml(d.original_doc_value)}</strong></li>`
        )
        .join("") +
      `</ul>`;
  } else {
    diffBox.style.display = "none";
  }

  // 6-dimension checks list
  const checksEl = document.getElementById("wb-checks-list");
  checksEl.innerHTML = (ver.checks || [])
    .map(
      (c) => `
      <div class="check-item ${c.status}">
        <strong>${escapeHtml(c.dimension)}</strong>
        <span style="text-align:right;">${escapeHtml(c.detail)}</span>
      </div>`
    )
    .join("");

  // Populate editable form fields
  const edu = (item.educations && item.educations[0]) || {};
  const cert = (item.certificates && item.certificates[0]) || {};
  const con = (item.contracts && item.contracts[0]) || {};

  document.getElementById("wb-name").value = item.name || "";
  document.getElementById("wb-id-number").value = item.id_number || "";
  document.getElementById("wb-id-until").value = item.id_is_permanent ? "长期" : item.id_valid_until || "";
  document.getElementById("wb-region").value = item.region_id || (state.regions[0] && state.regions[0].id) || 1;
  document.getElementById("wb-edu-level").value = edu.edu_level || "本科";
  document.getElementById("wb-full-time").checked = edu.is_full_time !== false;
  document.getElementById("wb-major").value = edu.major_raw || "";
  document.getElementById("wb-school").value = edu.school_name || "";
  document.getElementById("wb-grad-date").value = edu.grad_date || "";
  document.getElementById("wb-cert-name").value = cert.cert_name || "";
  document.getElementById("wb-cert-no").value = cert.cert_no || "";
  document.getElementById("wb-cert-issue").value = cert.issue_date || "";
  document.getElementById("wb-employer").value = con.employer_name || "";
  document.getElementById("wb-contract-end").value = con.is_open_ended ? "无固定期限" : con.end_date || "";
  document.getElementById("wb-seal-confirmed").checked = Boolean(con.seal_human_confirmed);
  document.getElementById("wb-seal-score-txt").textContent =
    con.seal_detect_score !== undefined ? `（离线红章检测得分：${Math.round(con.seal_detect_score * 100)}%）` : "";
  document.getElementById("wb-contract-pages").value = (con.extract_pages || [1, 3, 9]).join(",");

  const roleSel = document.getElementById("wb-assign-role");
  if (item.role_id) roleSel.value = String(item.role_id);

  // Enable/disable admit button
  const admitBtn = document.getElementById("btn-wb-admit");
  admitBtn.disabled = item.admitted || ver.overall_status === "DISQUALIFIED" || ver.overall_status === "MISSING_DOCS";
  admitBtn.textContent = item.admitted
    ? "已合格存入主库"
    : ver.overall_status === "DISQUALIFIED"
    ? "存在硬性不合格项（禁止入库）"
    : "合格存入主库（并加入本项目）";

  renderViewerAttachmentTabs(item);
}

function renderViewerAttachmentTabs(item) {
  const atts = item.attachments || [];
  const tabsBox = document.getElementById("viewer-attachment-tabs");
  tabsBox.innerHTML = atts
    .map(
      (a, i) => `
      <button class="doc-pill ${i === state.activeAttIdx ? "active" : ""}" onclick="selectViewerAttachment(${i})">
        ${escapeHtml(DOC_LABELS[a.doc_type] || a.doc_type)} (${escapeHtml(a.filename)})
      </button>`
    )
    .join("");
  updateViewerCanvas();
}

window.selectViewerAttachment = function (attIdx) {
  state.activeAttIdx = attIdx;
  state.viewerPage = 1;
  state.viewerZoom = 1.0;
  state.viewerRotate = 0;
  const item = state.batchItems[state.activeItemIdx];
  if (item) renderViewerAttachmentTabs(item);
};

function updateViewerCanvas() {
  const item = state.batchItems[state.activeItemIdx];
  if (!item || !item.attachments || !item.attachments.length) return;
  const att = item.attachments[state.activeAttIdx] || item.attachments[0];
  state.viewerTotalPages = att.page_count || 1;
  if (state.viewerPage > state.viewerTotalPages) state.viewerPage = 1;

  document.getElementById("viewer-doc-title").textContent = `${att.filename}（${DOC_LABELS[att.doc_type] || att.doc_type}）`;
  document.getElementById("viewer-page-indicator").textContent = `第 ${state.viewerPage} / ${state.viewerTotalPages} 页`;

  const imgEl = document.getElementById("viewer-image");
  const filePath = att.source_path || att.file_rel_path;
  imgEl.src = `/api/preview/page?path=${encodeURIComponent(filePath)}&page=${state.viewerPage}&dpi=150`;
  applyViewerTransform();

  const contractBar = document.getElementById("viewer-contract-bar");
  contractBar.style.display = att.doc_type === "CONTRACT" ? "flex" : "none";
}

function applyViewerTransform() {
  const imgEl = document.getElementById("viewer-image");
  imgEl.style.transform = `scale(${state.viewerZoom}) rotate(${state.viewerRotate}deg)`;
}

function collectEditedWorkbenchItem() {
  const item = JSON.parse(JSON.stringify(state.batchItems[state.activeItemIdx]));
  item.name = document.getElementById("wb-name").value.trim();
  item.id_number = document.getElementById("wb-id-number").value.trim().toUpperCase();
  const idUntilRaw = document.getElementById("wb-id-until").value.trim();
  if (idUntilRaw.includes("长期") || idUntilRaw === "9999-12-31") {
    item.id_is_permanent = true;
    item.id_valid_until = "9999-12-31";
  } else {
    item.id_is_permanent = false;
    item.id_valid_until = idUntilRaw;
  }
  item.region_id = Number(document.getElementById("wb-region").value);

  if (!item.educations || !item.educations.length) item.educations = [{}];
  item.educations[0].edu_level = document.getElementById("wb-edu-level").value;
  item.educations[0].is_full_time = document.getElementById("wb-full-time").checked;
  item.educations[0].major_raw = document.getElementById("wb-major").value.trim();
  item.educations[0].school_name = document.getElementById("wb-school").value.trim();
  item.educations[0].grad_date = document.getElementById("wb-grad-date").value;
  item.earliest_grad_date = item.educations[0].grad_date;

  const certName = document.getElementById("wb-cert-name").value.trim();
  if (certName) {
    if (!item.certificates || !item.certificates.length) {
      item.certificates = [{ is_permanent: true, valid_until: "9999-12-31" }];
    }
    item.certificates[0].cert_name = certName;
    item.certificates[0].cert_no = document.getElementById("wb-cert-no").value.trim();
    item.certificates[0].issue_date = document.getElementById("wb-cert-issue").value;
  }

  const emp = document.getElementById("wb-employer").value.trim();
  const cEnd = document.getElementById("wb-contract-end").value.trim();
  const cPages = document
    .getElementById("wb-contract-pages")
    .value.split(/[,，\s]+/)
    .map((x) => parseInt(x, 10))
    .filter((n) => !isNaN(n) && n >= 1);

  if (emp || (item.contracts && item.contracts.length)) {
    if (!item.contracts || !item.contracts.length) item.contracts = [{}];
    item.contracts[0].employer_name = emp;
    if (cEnd.includes("无固定") || cEnd === "9999-12-31") {
      item.contracts[0].is_open_ended = true;
      item.contracts[0].end_date = "9999-12-31";
    } else {
      item.contracts[0].is_open_ended = false;
      item.contracts[0].end_date = cEnd;
    }
    item.contracts[0].seal_human_confirmed = document.getElementById("wb-seal-confirmed").checked;
    item.contracts[0].extract_pages = cPages.length ? cPages : [1, 3, 9];
  }

  const roleVal = document.getElementById("wb-assign-role").value;
  item.role_id = roleVal ? Number(roleVal) : null;
  return item;
}

/* ==================== STEP 4: SOCIAL SECURITY RED-BOX & DOCX EXPORT ==================== */
async function renderStep4Roster() {
  if (!state.currentProjectId) {
    document.getElementById("step4-roster-box").innerHTML = `<div class="role-box">请先在第 1~2 步创建项目并选定拟派人员。</div>`;
    return;
  }
  const proj = await apiFetch(`/api/projects/${state.currentProjectId}`);
  state.currentProject = proj;
  const cands = proj.selected_candidates || [];
  const box = document.getElementById("step4-roster-box");

  if (!cands.length) {
    box.innerHTML = `<div class="role-box">当前尚未选定拟派人员，请返回第 2 步勾选或在第 3 步核验入库。</div>`;
    return;
  }

  box.innerHTML = `
    <table class="data-table">
      <thead>
        <tr>
          <th>标书章节号</th>
          <th>拟任岗位</th>
          <th>姓名</th>
          <th>所属地区（参保地/分公司）</th>
          <th>学历与专业</th>
          <th>职称/资格证</th>
          <th>劳动合同抽页（可微调）</th>
          <th>临时社保红框状态</th>
        </tr>
      </thead>
      <tbody>
        ${cands
          .map((c, idx) => {
            const p = c.person;
            const edu = (p.educations && p.educations[0]) || {};
            const cert = (p.certificates && p.certificates[0]) || {};
            const curCon = (p.contracts && p.contracts[0]) || {};
            const pagesArr =
              c.contract_pages_override && c.contract_pages_override.length
                ? c.contract_pages_override
                : curCon.extract_pages || [1, 3, 9];
            const ssCount = (c.social_security_pages || []).length;
            return `
            <tr>
              <td><code>1.${idx + 1}</code></td>
              <td><strong>${escapeHtml(c.role_name)}</strong></td>
              <td><strong>${escapeHtml(p.name)}</strong></td>
              <td><span class="badge badge-neutral">${escapeHtml(p.region_name)}</span></td>
              <td>${escapeHtml(edu.edu_level || "")} · ${escapeHtml(edu.major_raw || "")}</td>
              <td>${escapeHtml(cert.cert_name || "无")}</td>
              <td>
                <input type="text" value="${pagesArr.join(",")}" style="width:96px; padding:3px 7px; font-size:12px;"
                  onchange="updateCandidateContractPages(${p.id}, this.value)" />
              </td>
              <td>
                ${
                  ssCount > 0
                    ? `<span class="badge badge-ok">已合成 ${ssCount} 页(含红框/公章)</span>`
                    : `<span class="badge badge-warn">待匹配下方多人社保</span>`
                }
              </td>
            </tr>`;
          })
          .join("")}
      </tbody>
    </table>
  `;
}

window.updateCandidateContractPages = async function (personId, valStr) {
  const pages = valStr
    .split(/[,，\s]+/)
    .map((x) => parseInt(x, 10))
    .filter((n) => !isNaN(n) && n >= 1);
  try {
    await apiFetch(`/api/persons/${personId}/contract-pages`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ extract_pages: pages.length ? pages : [1, 3, 9] }),
    });
    showToast("已更新该人员的劳动合同导出抽取页码", "success");
  } catch (err) {
    showToast(err.message, "error");
  }
};

function renderSocialSecurityGallery(res) {
  const gal = document.getElementById("ss-match-gallery");
  gal.innerHTML = (res.results || [])
    .map((r) => {
      if (!r.matched) {
        return `<div class="role-box" style="border-color:var(--err-border); background:var(--err-bg);">
          <strong>${escapeHtml(r.name)}</strong>：未在多人社保文件夹中检索到姓名，请核查是否漏交社保页！
        </div>`;
      }
      const imgsHtml = (r.output_images || [])
        .map(
          (imgPath) => `
          <div class="ss-thumb-card">
            <img src="/api/preview/page?path=${encodeURIComponent(imgPath)}&page=1&dpi=150"
                 alt="${escapeHtml(r.name)}红框社保证明"
                 onclick="zoomPreviewImage('${encodeURIComponent(imgPath)}', '${escapeHtml(r.name)} - 红框社保与跨页公章预览')" />
            <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px; word-break:break-all;">
              ${escapeHtml(imgPath.split(/[\\/]/).pop())}
            </div>
          </div>`
        )
        .join("");

      return `
        <div class="role-box">
          <div style="display:flex; justify-content:space-between; align-items:center;">
            <strong>${escapeHtml(r.name)} — 命中文件：<code>${escapeHtml(r.source_file)}</code></strong>
            <span class="badge badge-ok">${escapeHtml(r.bundled_pages_desc)}</span>
          </div>
          <div class="ss-preview-grid">${imgsHtml}</div>
        </div>`;
    })
    .join("");
  renderStep4Roster();
}

window.zoomPreviewImage = function (encodedPath, title) {
  openModal(
    title,
    `<div style="text-align:center;">
      <img src="/api/preview/page?path=${encodedPath}&page=1&dpi=220" style="max-width:100%; border:1px solid var(--border-light);" />
    </div>`
  );
};

/* ==================== VIEW 2: MASTER LIBRARY ==================== */
async function loadMasterLibrary() {
  try {
    const ov = await apiFetch("/api/overview");
    state.overview = ov;
    state.regions = ov.regions || [];

    // Expiry warning banner
    const warnBanner = document.getElementById("expiry-alert-banner");
    const warns = ov.expiry_warnings || [];
    if (warns.length > 0) {
      warnBanner.style.display = "block";
      warnBanner.innerHTML =
        `<strong>证照/合同到期预警（近 90 天内共 ${warns.length} 项）：</strong> ` +
        warns
          .map(
            (w) =>
              `<span class="badge ${w.days_left < 0 ? "badge-err" : "badge-warn"}" style="margin-right:6px;">
                ${escapeHtml(w.region_name)}·${escapeHtml(w.name)}：${escapeHtml(w.item_type)} (${w.valid_until}${w.days_left < 0 ? " 已过期" : ` 剩${w.days_left}天`})
              </span>`
          )
          .join("");
    } else {
      warnBanner.style.display = "none";
    }

    // Region sidebar tree
    const tree = document.getElementById("library-region-tree");
    tree.innerHTML =
      `<button class="region-tree-item ${state.libRegionId === null ? "active" : ""}" onclick="filterLibraryRegion(null)">
        <span>全部地区汇总</span><span>${ov.total_persons}</span>
      </button>` +
      state.regions
        .map(
          (r) => `
        <button class="region-tree-item ${state.libRegionId === r.id ? "active" : ""}" onclick="filterLibraryRegion(${r.id})">
          <span>${escapeHtml(r.region_name)}</span><span>${r.person_count || 0}</span>
        </button>`
        )
        .join("");

    const kw = document.getElementById("library-search-input").value.trim();
    const qs = new URLSearchParams();
    if (state.libRegionId) qs.set("region_id", state.libRegionId);
    if (kw) qs.set("keyword", kw);
    const persons = await apiFetch(`/api/persons?${qs.toString()}`);
    renderLibraryTable(persons);
  } catch (err) {
    showToast(err.message, "error");
  }
}

window.filterLibraryRegion = function (rid) {
  state.libRegionId = rid;
  loadMasterLibrary();
};

function renderLibraryTable(persons) {
  const wrap = document.getElementById("library-table-wrap");
  if (!persons.length) {
    wrap.innerHTML = `<div class="role-box" style="text-align:center; color:var(--text-muted);">当前分类下暂无人员档案。</div>`;
    return;
  }

  wrap.innerHTML = `
    <table class="data-table">
      <thead>
        <tr>
          <th>姓名</th>
          <th>所属地区（调动同步移文件夹）</th>
          <th>学历与专业</th>
          <th>持有职称/资格证</th>
          <th>档案完整度标签</th>
          <th>本地透明文件夹相对路径</th>
          <th>操作</th>
        </tr>
      </thead>
      <tbody>
        ${persons
          .map((p) => {
            const edu = (p.educations && p.educations[0]) || {};
            const certs = (p.certificates || []).map((c) => c.cert_name).join("、") || "未收录";
            const comp = p.completeness || {};
            const tags = [
              comp.id_card ? `<span class="badge badge-ok">身份证</span>` : `<span class="badge badge-warn">缺身份证</span>`,
              comp.diploma ? `<span class="badge badge-ok">毕业证</span>` : `<span class="badge badge-neutral">无毕业证</span>`,
              comp.contract ? `<span class="badge badge-ok">劳动合同</span>` : `<span class="badge badge-neutral">合同未收录</span>`,
              comp.has_certificate ? `<span class="badge badge-ok">资格证</span>` : `<span class="badge badge-neutral">证书未收录</span>`,
            ].join(" ");

            const regSelect = `<select style="width:130px; padding:3px 6px; font-size:12px;" onchange="changePersonRegion(${p.id}, this.value)">
              ${state.regions
                .map((r) => `<option value="${r.id}" ${r.id === p.region_id ? "selected" : ""}>${escapeHtml(r.region_name)}</option>`)
                .join("")}
            </select>`;

            return `
            <tr>
              <td><strong>${escapeHtml(p.name)}</strong><br/><span style="font-size:11.5px; color:var(--text-muted);">${escapeHtml(p.id_number)}</span></td>
              <td>${regSelect}</td>
              <td>${escapeHtml(edu.edu_level || "")} · ${escapeHtml(edu.major_raw || "")}<br/><span style="font-size:11.5px; color:var(--text-muted);">毕业：${escapeHtml(edu.grad_date || "-")}</span></td>
              <td>${escapeHtml(certs)}</td>
              <td>${tags}</td>
              <td><span class="path-code">${escapeHtml(p.folder_rel_path)}/</span></td>
              <td>
                <button class="btn btn-sm" onclick="inspectPersonModal(${p.id})">查看原件档案</button>
              </td>
            </tr>`;
          })
          .join("")}
      </tbody>
    </table>
  `;
}

window.changePersonRegion = async function (personId, newRegionId) {
  try {
    const moved = await apiFetch(`/api/persons/${personId}/move-region`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ new_region_id: Number(newRegionId) }),
    });
    showToast(`已将 ${moved.name} 调动至【${moved.region_name}】，本地文件夹已同步迁移至 ${moved.folder_rel_path}/`, "success");
    loadMasterLibrary();
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.inspectPersonModal = async function (personId) {
  try {
    const p = await apiFetch(`/api/persons/${personId}`);
    const atts = (p.attachments || []).filter((a) => !a.is_archived);
    const attThumbs = atts
      .map(
        (a) => `
        <div class="ss-thumb-card">
          <img src="/api/preview/page?path=${encodeURIComponent(a.file_rel_path)}&page=1&dpi=140" alt="${escapeHtml(a.original_filename)}" />
          <div style="margin-top:6px; font-size:12px;">
            <strong>${escapeHtml(DOC_LABELS[a.doc_type] || a.doc_type)}</strong>（共 ${a.page_count} 页）<br/>
            <span class="path-code">${escapeHtml(a.file_rel_path)}</span>
          </div>
        </div>`
      )
      .join("");

    openModal(
      `${p.name} — 完整人员档案与本地原件（${p.region_name}）`,
      `<div>
        <p style="margin-top:0;"><strong>硬盘物理目录：</strong><span class="path-code">${escapeHtml(state.overview.vault_root)}/${escapeHtml(p.folder_rel_path)}/</span></p>
        <div class="ss-preview-grid">${attThumbs}</div>
      </div>`
    );
  } catch (err) {
    showToast(err.message, "error");
  }
};

function renderLegacyPreviewPlan(plan) {
  const box = document.getElementById("legacy-preview-box");
  if (!plan.items || !plan.items.length) {
    box.innerHTML = `<div class="role-box" style="background:#ffffff;">
      当前目录 <code>${escapeHtml(plan.target_root)}</code> 下未发现未归类的散装人员文件夹或简历（已存在地区目录：${escapeHtml((plan.already_classified_regions || []).join("、") || "无")}）。
    </div>`;
    return;
  }

  const ex = plan.excel_info || {};
  const excelBanner = ex.used
    ? `<div style="margin-bottom:8px; font-size:12.5px; color:var(--ok-text);">
        <strong>已读取 Excel 社保台账：</strong><code>${escapeHtml(ex.excel_filename)}</code>（工作表：${escapeHtml(ex.sheet_name)}，识别列：【${escapeHtml(ex.matched_columns.name)}】+【${escapeHtml(ex.matched_columns.ss_location)}】，共 ${ex.total_excel_rows} 条记录）
      </div>`
    : `<div style="margin-bottom:8px; font-size:12.5px; color:var(--warn-text);">未指定 Excel 文件，当前按文件夹内合同/简历文字线索自动推断地区。</div>`;

  const sumBadges = Object.entries(plan.summary_by_region || {})
    .map(([r, cnt]) => `<span class="badge ${r === "待确认地区" ? "badge-warn" : "badge-ok"}">${escapeHtml(r)}：${cnt} 人</span>`)
    .join(" ");

  const rowsHtml = plan.items
    .map(
      (it, idx) => `
      <tr>
        <td><strong>${escapeHtml(it.person_name)}</strong></td>
        <td><code>${escapeHtml(it.source_name)}</code> (${it.source_type === "PERSON_FOLDER" ? `${it.file_count}个文件` : "单份简历"})</td>
        <td>
          <input type="text" value="${escapeHtml(it.target_region_name)}" style="width:140px; padding:3px 7px; font-size:12.5px;"
            onchange="updateLegacyItemRegion(${idx}, this.value)" />
        </td>
        <td><span class="path-code">${escapeHtml(plan.target_root)}\\${escapeHtml(it.target_region_name)}\\${escapeHtml(it.person_name)}\\</span></td>
        <td style="font-size:12px; color:var(--text-secondary);">${escapeHtml(it.evidence)}</td>
      </tr>`
    )
    .join("");

  box.innerHTML = `
    <div class="role-box" style="background:#ffffff; margin-top:10px;">
      ${excelBanner}
      <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px; margin-bottom:10px;">
        <div><strong>预检统计（共 ${plan.total_to_migrate} 人待归类，Excel 精准命中 ${plan.excel_matched_count} 人）：</strong> ${sumBadges}</div>
        <div class="btn-row">
          <label style="font-size:12.5px; display:inline-flex; align-items:center; gap:5px;">
            <input id="chk-set-vault-root" type="checkbox" /> 整理后同时将该目录设为主资料库路径
          </label>
          <button class="btn btn-primary" onclick="executeLegacyMigrationNow()">确认无误，执行物理文件夹归类</button>
        </div>
      </div>
      <table class="data-table">
        <thead>
          <tr>
            <th>识别姓名</th>
            <th>原未分类文件夹/简历</th>
            <th>拟归入地区（可手动改）</th>
            <th>整理后目标硬盘路径</th>
            <th>匹配依据</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    </div>
  `;
}

window.updateLegacyItemRegion = function (idx, newVal) {
  if (!state.legacyPlan || !state.legacyPlan.items[idx]) return;
  state.legacyPlan.items[idx].target_region_name = newVal.trim() || "待确认地区";
  renderLegacyPreviewPlan(state.legacyPlan);
};

window.executeLegacyMigrationNow = async function () {
  if (!state.legacyPlan) return;
  try {
    const setAsRoot = document.getElementById("chk-set-vault-root")?.checked || false;
    const res = await apiFetch("/api/legacy/execute", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        target_root: state.legacyPlan.target_root,
        items: state.legacyPlan.items,
        set_as_vault_root: setAsRoot,
      }),
    });
    document.getElementById("legacy-preview-box").innerHTML = `
      <div class="role-box" style="background:#f0fdf4; border-color:#86efac; margin-top:10px;">
        <strong style="color:var(--ok-text);">归类整理完成！已将 ${res.migrated_count} 名人员自动移入对应的【社保缴纳地】子目录。</strong>
        <div style="margin-top:6px; font-size:12px; color:var(--text-secondary);">
          回滚保护日志已生成：<span class="path-code">${escapeHtml(res.rollback_log_path)}</span>
          <button class="btn btn-sm btn-danger-outline" style="margin-left:10px;" onclick="undoLegacyMigration('${encodeURIComponent(res.rollback_log_path)}')">一键撤销回滚至原状</button>
        </div>
      </div>
    `;
    showToast(`成功按 Excel 社保缴纳地归类 ${res.migrated_count} 人！`, "success");
    loadMasterLibrary();
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.undoLegacyMigration = async function (encodedLogPath) {
  try {
    const logPath = decodeURIComponent(encodedLogPath);
    const res = await apiFetch("/api/legacy/rollback", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ rollback_log_path: logPath }),
    });
    showToast(`已无损撤销回滚 ${res.restored_count} 项文件/文件夹至原位置`, "success");
    document.getElementById("btn-legacy-preview").click();
    loadMasterLibrary();
  } catch (err) {
    showToast(err.message, "error");
  }
};

/* ==================== VIEW 3: DICTIONARIES ==================== */
async function loadDictionariesView() {
  state.dictionaries = await apiFetch("/api/dictionaries");
  renderDictCategoryBox("dict-majors-box", "major_categories");
  renderDictCategoryBox("dict-certs-box", "equiv_certs");
}

function renderDictCategoryBox(containerId, dictType) {
  const box = document.getElementById(containerId);
  const mapObj = state.dictionaries[dictType] || {};
  box.innerHTML = Object.entries(mapObj)
    .map(
      ([catName, items]) => `
      <div class="role-box">
        <div style="display:flex; justify-content:space-between; align-items:center;">
          <strong>${escapeHtml(catName)}</strong>
          <div class="btn-row">
            <button class="btn btn-sm" onclick="promptAddDictTerm('${dictType}', '${escapeHtml(catName)}')">+ 添加词条</button>
          </div>
        </div>
        <div class="tag-cloud">
          ${items
            .map(
              (term, idx) => `
            <span class="dict-tag">
              ${escapeHtml(term)}
              <button title="移除" onclick="removeDictTerm('${dictType}', '${escapeHtml(catName)}', ${idx})">&times;</button>
            </span>`
            )
            .join("")}
        </div>
      </div>`
    )
    .join("");
}

window.promptAddDictTerm = async function (dictType, catName) {
  const val = prompt(`向【${catName}】中添加新匹配词条：`);
  if (!val || !val.trim()) return;
  const arr = state.dictionaries[dictType][catName] || [];
  if (!arr.includes(val.trim())) arr.push(val.trim());
  state.dictionaries[dictType][catName] = arr;
  await apiFetch("/api/dictionaries", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(state.dictionaries),
  });
  loadDictionariesView();
  showToast("词条已永久保存至本地词典", "success");
};

window.removeDictTerm = async function (dictType, catName, idx) {
  state.dictionaries[dictType][catName].splice(idx, 1);
  await apiFetch("/api/dictionaries", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(state.dictionaries),
  });
  loadDictionariesView();
};

/* ==================== VIEW 4: SETTINGS & REGIONS ==================== */
async function renderSettingsView() {
  const ov = await apiFetch("/api/overview");
  state.overview = ov;
  state.regions = ov.regions || [];
  populateRegionDropdowns();

  document.getElementById("cfg-vault-root").value = ov.settings.vault_root || ov.vault_root;
  document.getElementById("cfg-company-name").value = ov.settings.company_default_name || "";
  document.getElementById("cfg-export-dpi").value = String(ov.settings.export_dpi || 180);

  const tblBox = document.getElementById("settings-regions-table");
  tblBox.innerHTML = `
    <table class="data-table">
      <thead>
        <tr>
          <th>地区分类目录名</th>
          <th>绑定劳动合同/参保单位标准全称</th>
          <th>档案人数</th>
        </tr>
      </thead>
      <tbody>
        ${state.regions
          .map(
            (r) => `
          <tr>
            <td><strong>${escapeHtml(r.region_name)}</strong></td>
            <td>${escapeHtml(r.entity_full_name)}</td>
            <td>${r.person_count || 0} 人</td>
          </tr>`
          )
          .join("")}
      </tbody>
    </table>
  `;
}

/* ==================== DOM EVENT BINDINGS ==================== */
document.addEventListener("DOMContentLoaded", () => {
  bootstrap();

  // Top nav
  document.querySelectorAll(".nav-tab").forEach((btn) => {
    btn.addEventListener("click", () => switchMainView(btn.dataset.view));
  });

  // Workflow stepper
  document.querySelectorAll(".step-card").forEach((card) => {
    card.addEventListener("click", () => switchWorkflowStep(card.dataset.step));
  });

  document.getElementById("btn-close-modal").addEventListener("click", closeModal);
  document.getElementById("common-modal").addEventListener("click", (e) => {
    if (e.target.id === "common-modal") closeModal();
  });

  // Validity mode toggle
  document.getElementById("proj-validity-mode").addEventListener("change", (e) => {
    const v = e.target.value;
    document.getElementById("wrap-buffer-months").style.display = v === "BUFFER_MONTHS" ? "flex" : "none";
    document.getElementById("wrap-service-end").style.display = v === "SERVICE_END" ? "flex" : "none";
  });

  // Step 1: Load demo Word template
  document.getElementById("btn-load-demo-tpl").addEventListener("click", async () => {
    try {
      const tplPath = state.overview?.demo_info?.sample_template_path;
      const res = await apiFetch("/api/templates/analyze-local", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ template_path: tplPath }),
      });
      renderTemplateAnalysis(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Step 1: Upload or drag-and-drop custom .docx template
  async function handleTemplateFileUpload(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".docx")) {
      showToast("请上传 .docx 格式的 Word 标书模板", "error");
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    try {
      const res = await apiFetch("/api/templates/upload-analyze", { method: "POST", body: fd });
      renderTemplateAnalysis(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  }

  document.getElementById("input-tpl-file").addEventListener("change", async (e) => {
    const f = e.target.files[0];
    await handleTemplateFileUpload(f);
    e.target.value = "";
  });

  const tplDropzone = document.getElementById("tpl-dropzone");
  if (tplDropzone) {
    ["dragenter", "dragover"].forEach((evtName) => {
      tplDropzone.addEventListener(evtName, (e) => {
        e.preventDefault();
        e.stopPropagation();
        tplDropzone.classList.add("is-dragover");
      });
    });
    ["dragleave", "dragend"].forEach((evtName) => {
      tplDropzone.addEventListener(evtName, (e) => {
        e.preventDefault();
        e.stopPropagation();
        tplDropzone.classList.remove("is-dragover");
      });
    });
    tplDropzone.addEventListener("drop", async (e) => {
      e.preventDefault();
      e.stopPropagation();
      tplDropzone.classList.remove("is-dragover");
      const f = e.dataTransfer?.files?.[0];
      await handleTemplateFileUpload(f);
    });
  }

  // Step 1: Fill & parse demo tender requirements
  document.getElementById("btn-fill-demo-req").addEventListener("click", () => {
    document.getElementById("proj-raw-req").value = state.overview?.demo_info?.sample_requirements_text || "";
    document.getElementById("btn-parse-req").click();
  });

  document.getElementById("btn-parse-req").addEventListener("click", async () => {
    const raw = document.getElementById("proj-raw-req").value.trim();
    if (!raw) {
      showToast("请先粘贴招标文件人员要求文字", "error");
      return;
    }
    try {
      const parsed = await apiFetch("/api/projects/parse-requirements", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ raw_text: raw }),
      });
      document.getElementById("proj-benchmark-date").value = parsed.benchmark_date;
      document.getElementById("proj-validity-mode").value = parsed.validity_mode;
      document.getElementById("proj-validity-mode").dispatchEvent(new Event("change"));
      if (parsed.validity_buffer_months) {
        document.getElementById("proj-buffer-months").value = parsed.validity_buffer_months;
      }
      // If template already derived required_docs, preserve template-driven docs!
      const tplDocs = state.currentTemplateConfig?.derived_required_docs;
      state.currentRoles = parsed.roles.map((r) => ({
        ...r,
        required_docs: tplDocs && tplDocs.length ? [...tplDocs] : r.required_docs,
      }));
      renderRolesEditor();
      showToast(`已离线提取预填 ${parsed.roles.length} 个岗位条件，请核对微调`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-add-empty-role").addEventListener("click", () => {
    const tplDocs = state.currentTemplateConfig?.derived_required_docs || ["ID_CARD", "DIPLOMA"];
    state.currentRoles.push({
      role_name: "新增岗位",
      headcount: 1,
      min_education: "本科",
      require_full_time: false,
      require_degree: false,
      allowed_majors: ["计算机类"],
      min_work_years: 3,
      min_cert_years: 0,
      required_certs: [],
      required_docs: [...tplDocs],
    });
    renderRolesEditor();
  });

  document.getElementById("btn-save-project-match").addEventListener("click", saveProjectAndMatch);
  document.getElementById("btn-refresh-match").addEventListener("click", runLibraryMatch);
  document.getElementById("btn-goto-step3").addEventListener("click", () => switchWorkflowStep(3));
  document.getElementById("btn-confirm-selection-step4").addEventListener("click", confirmSelectionAndGotoStep4);
  document.getElementById("btn-back-to-step2").addEventListener("click", () => switchWorkflowStep(2));

  // Step 3: Demo batch scan
  document.getElementById("btn-scan-demo-batch").addEventListener("click", async () => {
    const demoDir = state.overview?.demo_info?.incoming_batch_dir;
    document.getElementById("local-batch-path").value = demoDir || "";
    try {
      showToast("正在运行本地 RapidOCR 与红章预检，请稍候...");
      const res = await apiFetch("/api/verify/scan-local-dir", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          folder_path: demoDir,
          project_id: state.currentProjectId,
        }),
      });
      loadBatchIntoWorkbench(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Step 3: Local directory scan
  document.getElementById("btn-scan-local-path").addEventListener("click", async () => {
    const p = document.getElementById("local-batch-path").value.trim();
    if (!p) {
      showToast("请输入本地文件夹路径", "error");
      return;
    }
    try {
      showToast("正在执行离线 OCR 识别与六维核验...");
      const res = await apiFetch("/api/verify/scan-local-dir", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          folder_path: p,
          project_id: state.currentProjectId,
          default_region_id: Number(document.getElementById("batch-default-region").value),
        }),
      });
      loadBatchIntoWorkbench(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Step 3: Folder upload (webkitdirectory)
  document.getElementById("input-batch-folder").addEventListener("change", async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    const fd = new FormData();
    const rels = [];
    files.forEach((f) => {
      fd.append("files", f);
      rels.push(f.webkitRelativePath || f.name);
    });
    fd.append("relative_paths", JSON.stringify(rels));
    if (state.currentProjectId) fd.append("project_id", state.currentProjectId);
    fd.append("default_region_id", document.getElementById("batch-default-region").value);

    try {
      showToast(`正在上传并离线核验 ${files.length} 个文件...`);
      const res = await apiFetch("/api/verify/upload-folders", { method: "POST", body: fd });
      loadBatchIntoWorkbench(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Viewer controls
  document.getElementById("btn-prev-page").addEventListener("click", () => {
    if (state.viewerPage > 1) {
      state.viewerPage--;
      updateViewerCanvas();
    }
  });
  document.getElementById("btn-next-page").addEventListener("click", () => {
    if (state.viewerPage < state.viewerTotalPages) {
      state.viewerPage++;
      updateViewerCanvas();
    }
  });
  document.getElementById("btn-zoom-in").addEventListener("click", () => {
    state.viewerZoom = Math.min(2.6, state.viewerZoom + 0.2);
    applyViewerTransform();
  });
  document.getElementById("btn-zoom-out").addEventListener("click", () => {
    state.viewerZoom = Math.max(0.5, state.viewerZoom - 0.2);
    applyViewerTransform();
  });
  document.getElementById("btn-zoom-reset").addEventListener("click", () => {
    state.viewerZoom = 1.0;
    state.viewerRotate = 0;
    applyViewerTransform();
  });
  document.getElementById("btn-rotate-img").addEventListener("click", () => {
    state.viewerRotate = (state.viewerRotate + 90) % 360;
    applyViewerTransform();
  });
  [
    ["btn-jump-p1", 1],
    ["btn-jump-p3", 3],
    ["btn-jump-p9", 9],
  ].forEach(([btnId, pno]) => {
    document.getElementById(btnId).addEventListener("click", () => {
      state.viewerPage = Math.min(pno, state.viewerTotalPages);
      updateViewerCanvas();
    });
  });

  // Workbench recheck & admit
  document.getElementById("btn-wb-recheck").addEventListener("click", async () => {
    try {
      const edited = collectEditedWorkbenchItem();
      const updated = await apiFetch("/api/verify/recheck-item", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          batch_id: state.batchId,
          item_index: state.activeItemIdx,
          project_id: state.currentProjectId,
          role_id: edited.role_id,
          person_data: edited,
          override_name_consistency: true,
        }),
      });
      state.batchItems[state.activeItemIdx] = updated;
      renderWorkbenchTabs();
      renderActiveWorkbenchItem();
      showToast("已按修改后的信息重新执行六维核验", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-wb-admit").addEventListener("click", async () => {
    try {
      const edited = collectEditedWorkbenchItem();
      const res = await apiFetch("/api/verify/admit", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          batch_id: state.batchId,
          item_index: state.activeItemIdx,
          person_data: edited,
          assign_to_project_role_id: edited.role_id,
        }),
      });
      state.batchItems[state.activeItemIdx].admitted = true;
      renderWorkbenchTabs();
      renderActiveWorkbenchItem();
      if (state.currentProjectId && edited.role_id) {
        state.selectedMap[`${edited.role_id}_${res.person.id}`] = {
          role_id: edited.role_id,
          person_id: res.person.id,
          match_status: "QUALIFIED",
        };
      }
      showToast(`【${res.person.name}】已归档至 ${res.person.folder_rel_path}/ 并同步入库！`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-export-issues-xlsx").addEventListener("click", () => {
    if (!state.batchId) return;
    window.location.href = `/api/verify/${state.batchId}/issues-excel`;
  });

  // Step 4: Social Security Red-Box matching
  document.getElementById("btn-demo-social-security").addEventListener("click", async () => {
    if (!state.currentProjectId) {
      showToast("请先完成前两步保存项目并选定拟派人员", "error");
      return;
    }
    const ssDir = state.overview?.demo_info?.sample_social_security_dir;
    document.getElementById("local-ss-path").value = ssDir || "";
    try {
      const res = await apiFetch(`/api/projects/${state.currentProjectId}/social-security/local`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ social_folder_path: ssDir }),
      });
      renderSocialSecurityGallery(res);
      showToast(`成功匹配 ${res.matched_count} 人社保并完成红框与跨页公章合成！`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-local-ss-match").addEventListener("click", async () => {
    if (!state.currentProjectId) return;
    const p = document.getElementById("local-ss-path").value.trim();
    if (!p) {
      showToast("请输入本地社保文件夹路径", "error");
      return;
    }
    try {
      const res = await apiFetch(`/api/projects/${state.currentProjectId}/social-security/local`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ social_folder_path: p }),
      });
      renderSocialSecurityGallery(res);
      showToast(`成功匹配 ${res.matched_count} 人社保证明`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("input-ss-files").addEventListener("change", async (e) => {
    if (!state.currentProjectId) return;
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    const fd = new FormData();
    files.forEach((f) => fd.append("files", f));
    try {
      const res = await apiFetch(`/api/projects/${state.currentProjectId}/social-security/upload`, {
        method: "POST",
        body: fd,
      });
      renderSocialSecurityGallery(res);
      showToast(`已合成 ${res.matched_count} 人的红框社保证明`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Step 4: Final Word Export
  document.getElementById("btn-export-final-docx").addEventListener("click", async () => {
    if (!state.currentProjectId) {
      showToast("请先创建项目并选定人员", "error");
      return;
    }
    try {
      showToast("正在执行章节自动编号、客观表填充与高清附图排版...");
      const res = await apiFetch(`/api/projects/${state.currentProjectId}/export-docx`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          export_separate: true,
          template_config_override: state.currentTemplateConfig,
        }),
      });

      const sepLinks = (res.separate_docx_paths || [])
        .map((sp) => {
          const fname = sp.split(/[\\/]/).pop();
          return `<a class="btn btn-sm" href="/api/download?path=${encodeURIComponent(sp)}">下载单人版：${escapeHtml(fname)}</a>`;
        })
        .join(" ");

      document.getElementById("export-download-box").innerHTML = `
        <div class="role-box" style="background:#f0fdf4; border-color:#86efac;">
          <div style="margin-bottom:10px;">
            <strong style="color:var(--ok-text); font-size:14px;">标书人员 Word 套打完成（共 ${res.exported_count} 人，章节已按 1.1 → 1.2 自动递增，履历区已留白）！</strong>
          </div>
          <div class="btn-row" style="margin-bottom:10px;">
            <a class="btn" href="/api/download?path=${encodeURIComponent(res.combined_docx_path)}">
              下载《合并编号版完整人员标书 Word (.docx)》
            </a>
          </div>
          <div class="btn-row">${sepLinks}</div>
          <div style="margin-top:8px; font-size:12px; color:var(--text-muted);">
            本地文件同时已保存在：<span class="path-code">${escapeHtml(res.combined_docx_path)}</span>
          </div>
        </div>
      `;
      showToast("标书 Word 文档已成功生成！", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Library search
  document.getElementById("btn-library-search").addEventListener("click", loadMasterLibrary);

  // Legacy D:\投标人员资料库 Excel Regional Migration Handlers
  document.getElementById("btn-legacy-demo").addEventListener("click", () => {
    const ld = state.overview?.legacy_demo;
    if (ld) {
      document.getElementById("legacy-target-dir").value = ld.legacy_dir;
      document.getElementById("legacy-excel-path").value = ld.legacy_excel;
      document.getElementById("btn-legacy-preview").click();
    }
  });

  document.getElementById("input-legacy-excel-file").addEventListener("change", async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    const fd = new FormData();
    fd.append("file", f);
    try {
      const res = await apiFetch("/api/legacy/upload-excel", { method: "POST", body: fd });
      document.getElementById("legacy-excel-path").value = res.excel_path;
      showToast(`已加载 Excel 台账：${res.filename}`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-legacy-preview").addEventListener("click", async () => {
    const targetRoot = document.getElementById("legacy-target-dir").value.trim();
    const excelPath = document.getElementById("legacy-excel-path").value.trim();
    try {
      const res = await apiFetch("/api/legacy/preview", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ target_root: targetRoot, excel_path: excelPath }),
      });
      state.legacyPlan = res;
      renderLegacyPreviewPlan(res);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Dictionary add category buttons
  document.getElementById("btn-add-major-cat").addEventListener("click", async () => {
    const name = prompt("输入新增专业大类名称（如：环境科学与工程类）：");
    if (!name || !name.trim()) return;
    state.dictionaries.major_categories[name.trim()] = [];
    await apiFetch("/api/dictionaries", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(state.dictionaries),
    });
    loadDictionariesView();
  });

  document.getElementById("btn-add-equiv-cat").addEventListener("click", async () => {
    const name = prompt("输入新增等效证书组名称：");
    if (!name || !name.trim()) return;
    state.dictionaries.equiv_certs[name.trim()] = [];
    await apiFetch("/api/dictionaries", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(state.dictionaries),
    });
    loadDictionariesView();
  });

  // Settings: Add region & save settings
  document.getElementById("btn-new-region").addEventListener("click", async () => {
    const rname = prompt("请输入新地区/分公司目录名称（如：上海分公司）：");
    if (!rname || !rname.trim()) return;
    const entity = prompt("请输入该地区绑定的劳动合同签约单位标准全称：", `${state.overview?.settings?.company_default_name || ""}${rname.trim()}`);
    try {
      await apiFetch("/api/regions", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ region_name: rname.trim(), entity_full_name: (entity || "").trim(), entity_aliases: [] }),
      });
      renderSettingsView();
      showToast(`已创建地区【${rname.trim()}】及对应本地目录`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("btn-save-settings").addEventListener("click", async () => {
    try {
      await apiFetch("/api/settings", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          vault_root: document.getElementById("cfg-vault-root").value.trim(),
          company_default_name: document.getElementById("cfg-company-name").value.trim(),
          export_dpi: Number(document.getElementById("cfg-export-dpi").value),
        }),
      });
      showToast("本地存储路径与导出设置已保存", "success");
      renderSettingsView();
    } catch (err) {
      showToast(err.message, "error");
    }
  });
});
