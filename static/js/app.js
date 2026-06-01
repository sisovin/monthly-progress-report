const DEFAULT_WORKSHEET_PREFERENCE = 'Overall-Workplan-June-2026';
let lastPayload = null;
let masterPlanController = null;
let dashboardOverviewPayload = null;

function compactChartLabel(label, maxLength = 18) {
    const text = String(label || '').replace(/\.xlsx$/i, '').trim();
    if (!text) return '—';

    const workbookAliases = new Map([
        ['FINAL-MASTER-PLAN', 'Final Master'],
        ['ODM-BTB-Monthly-Workplan', 'ODM BTB'],
        ['ODM-SNKMRS -Monthly-Workplan', 'ODM SNK+MRS'],
        ['ODM-THKSPL-Monthly-Workplan', 'ODM THK+SPL'],
        ['Overall-Monthly-Workplan', 'Overall'],
        ['PC-Monthly-Workplan', 'PC'],
        ['master_plan', 'Master Plan'],
    ]);

    if (workbookAliases.has(text)) {
        return workbookAliases.get(text);
    }

    return text.length > maxLength ? `${text.slice(0, maxLength - 1)}…` : text;
}

function drawYAxisScale(context, { padding, chartHeight, width, maxValue }) {
    context.fillStyle = '#64748b';
    context.font = '11px sans-serif';
    context.textAlign = 'right';
    context.textBaseline = 'middle';

    for (let i = 0; i <= 4; i += 1) {
        const y = padding.top + (chartHeight / 4) * i;
        const tickValue = Math.round(maxValue - (maxValue / 4) * i);
        context.fillText(String(tickValue), padding.left - 8, y);
    }

    context.textBaseline = 'alphabetic';
    context.textAlign = 'center';
}

function drawLegend(context, items, { x, y }) {
    context.font = '12px sans-serif';
    context.textAlign = 'left';
    context.textBaseline = 'middle';

    let offsetX = x;
    items.forEach((item) => {
        context.fillStyle = item.color;
        context.fillRect(offsetX, y - 4, 10, 10);
        context.fillStyle = '#cbd5e1';
        context.fillText(item.label, offsetX + 16, y + 1);
        offsetX += 16 + context.measureText(item.label).width + 20;
    });
}

function escapeHtml(value) {
    return String(value ?? '')
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;');
}

async function parseJsonResponse(response, fallbackMessage = 'The server returned an unexpected response.') {
    const contentType = response.headers.get('content-type') || '';
    const rawText = await response.text();

    if (!rawText.trim()) {
        return {};
    }

    if (contentType.includes('application/json')) {
        try {
            return JSON.parse(rawText);
        } catch {
            throw new Error('The server returned malformed JSON.');
        }
    }

    const normalized = rawText.trim().toLowerCase();
    if (normalized.startsWith('<!doctype') || normalized.startsWith('<html')) {
        throw new Error(fallbackMessage);
    }

    try {
        return JSON.parse(rawText);
    } catch {
        throw new Error(fallbackMessage);
    }
}

function setupNavigation() {
    const mobileToggle = document.getElementById('mobile-menu-toggle');
    const mobileNav = document.getElementById('mobile-nav');
    const reportsToggle = document.getElementById('reports-dropdown-toggle');
    const reportsSubmenu = document.getElementById('reports-submenu');
    const reportsWrap = document.getElementById('reports-dropdown-wrap');

    mobileToggle?.addEventListener('click', () => {
        const isOpen = !mobileNav?.classList.contains('hidden');
        mobileNav?.classList.toggle('hidden', isOpen);
        mobileToggle.setAttribute('aria-expanded', String(!isOpen));
    });

    reportsToggle?.addEventListener('click', (event) => {
        event.stopPropagation();
        const isOpen = !reportsSubmenu?.classList.contains('hidden');
        reportsSubmenu?.classList.toggle('hidden', isOpen);
        reportsToggle.setAttribute('aria-expanded', String(!isOpen));
    });

    document.addEventListener('click', (event) => {
        if (!reportsWrap?.contains(event.target)) {
            reportsSubmenu?.classList.add('hidden');
            reportsToggle?.setAttribute('aria-expanded', 'false');
        }
    });
}

function setupOverviewTabs() {
    const tabButtons = [...document.querySelectorAll('.overview-tab-btn')];
    const panels = [...document.querySelectorAll('[data-overview-panel]')];

    if (!tabButtons.length || !panels.length) {
        return;
    }

    const activateOverview = (key) => {
        tabButtons.forEach((button) => {
            const active = button.dataset.overviewTab === key;
            button.className = active
                ? 'overview-tab-btn rounded-xl bg-brand-600 px-4 py-2 text-sm font-semibold text-white'
                : 'overview-tab-btn rounded-xl px-4 py-2 text-sm font-semibold text-slate-300 transition hover:bg-white/10';
            button.setAttribute('aria-selected', String(active));
        });

        panels.forEach((panel) => {
            panel.classList.toggle('hidden', panel.dataset.overviewPanel !== key);
        });
    };

    tabButtons.forEach((button) => {
        button.addEventListener('click', () => activateOverview(button.dataset.overviewTab));
    });
}

function setupTopLevelNavigation() {
    const masterPlanLinks = [...document.querySelectorAll('[data-nav-target="master-plan"]')];
    const masterPlanSection = document.getElementById('master-plan-section');
    const overviewSwitcherSection = document.getElementById('overview-switcher-section');
    const overviewPanels = [...document.querySelectorAll('[data-overview-panel]')];

    if (!masterPlanLinks.length || !masterPlanSection || !overviewSwitcherSection || !overviewPanels.length) {
        return;
    }

    const showMasterPlan = async () => {
        masterPlanSection.classList.remove('hidden');
        overviewSwitcherSection.classList.add('hidden');
        overviewPanels.forEach((panel) => panel.classList.add('hidden'));

        if (masterPlanController?.ensureLoaded) {
            await masterPlanController.ensureLoaded();
        }

        masterPlanSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    };

    masterPlanLinks.forEach((link) => {
        link.addEventListener('click', async (event) => {
            event.preventDefault();
            await showMasterPlan();
        });
    });
}

function drawLineChart(canvas, labels, values, color) {
    if (!canvas) return;

    const context = canvas.getContext('2d');
    if (!context) return;

    const pixelRatio = window.devicePixelRatio || 1;
    const bounds = canvas.getBoundingClientRect();
    const width = Math.max(320, bounds.width || 600);
    const height = Math.max(240, bounds.height || 260);

    canvas.width = width * pixelRatio;
    canvas.height = height * pixelRatio;
    context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
    context.clearRect(0, 0, width, height);

    const padding = { top: 28, right: 22, bottom: 54, left: 50 };
    const chartWidth = width - padding.left - padding.right;
    const chartHeight = height - padding.top - padding.bottom;
    const maxValue = Math.max(...values, 1);

    context.strokeStyle = 'rgba(148, 163, 184, 0.25)';
    context.lineWidth = 1;
    for (let i = 0; i <= 4; i += 1) {
        const y = padding.top + (chartHeight / 4) * i;
        context.beginPath();
        context.moveTo(padding.left, y);
        context.lineTo(width - padding.right, y);
        context.stroke();
    }

    drawYAxisScale(context, { padding, chartHeight, width, maxValue });

    context.beginPath();
    values.forEach((value, index) => {
        const x = padding.left + (chartWidth / Math.max(values.length - 1, 1)) * index;
        const y = padding.top + chartHeight - (value / maxValue) * chartHeight;
        if (index === 0) context.moveTo(x, y);
        else context.lineTo(x, y);
    });

    context.strokeStyle = color;
    context.lineWidth = 3;
    context.stroke();

    context.fillStyle = color;
    values.forEach((value, index) => {
        const x = padding.left + (chartWidth / Math.max(values.length - 1, 1)) * index;
        const y = padding.top + chartHeight - (value / maxValue) * chartHeight;
        context.beginPath();
        context.arc(x, y, 4, 0, Math.PI * 2);
        context.fill();
    });

    context.fillStyle = '#94a3b8';
    context.font = '12px sans-serif';
    context.textAlign = 'center';
    labels.forEach((label, index) => {
        const x = padding.left + (chartWidth / Math.max(labels.length - 1, 1)) * index;
        context.fillText(compactChartLabel(label, 14), x, height - 18);
    });

    drawLegend(context, [{ label: 'Imported records', color }], { x: padding.left, y: 12 });
}

function drawGroupedBarChart(canvas, labels, completed, progress, risk) {
    if (!canvas) return;

    const context = canvas.getContext('2d');
    if (!context) return;

    const pixelRatio = window.devicePixelRatio || 1;
    const bounds = canvas.getBoundingClientRect();
    const width = Math.max(320, bounds.width || 600);
    const height = Math.max(240, bounds.height || 260);

    canvas.width = width * pixelRatio;
    canvas.height = height * pixelRatio;
    context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
    context.clearRect(0, 0, width, height);

    const padding = { top: 28, right: 22, bottom: 60, left: 50 };
    const chartWidth = width - padding.left - padding.right;
    const chartHeight = height - padding.top - padding.bottom;
    const maxValue = Math.max(...completed, ...progress, ...risk, 1);

    context.strokeStyle = 'rgba(148, 163, 184, 0.25)';
    context.lineWidth = 1;
    for (let i = 0; i <= 4; i += 1) {
        const y = padding.top + (chartHeight / 4) * i;
        context.beginPath();
        context.moveTo(padding.left, y);
        context.lineTo(width - padding.right, y);
        context.stroke();
    }

    drawYAxisScale(context, { padding, chartHeight, width, maxValue });

    const groupWidth = chartWidth / labels.length;
    const barWidth = Math.min(20, groupWidth / 5);
    const colors = ['#22c55e', '#f59e0b', '#ef4444'];

    labels.forEach((label, index) => {
        const baseX = padding.left + groupWidth * index + groupWidth / 2;
        const values = [completed[index], progress[index], risk[index]];

        values.forEach((value, valueIndex) => {
            const barHeight = (value / maxValue) * chartHeight;
            const x = baseX + (valueIndex - 1) * (barWidth + 5) - barWidth / 2;
            const y = padding.top + chartHeight - barHeight;
            context.fillStyle = colors[valueIndex];
            context.fillRect(x, y, barWidth, barHeight);
        });

        context.fillStyle = '#94a3b8';
        context.font = '12px sans-serif';
        context.textAlign = 'center';
        context.fillText(compactChartLabel(label, 14), baseX, height - 20);
    });

    drawLegend(context, [
        { label: 'Completed', color: colors[0] },
        { label: 'In progress', color: colors[1] },
        { label: 'At risk', color: colors[2] },
    ], { x: padding.left, y: 12 });
}

function setupOverviewCharts() {
    const trendCanvas = document.getElementById('racha-trend-chart');
    const outputCanvas = document.getElementById('racha-output-chart');

    const paintCharts = () => {
        const trend = dashboardOverviewPayload?.trend?.length
            ? dashboardOverviewPayload.trend
            : [
                { label: 'No Data', value: 0 },
                { label: 'Import', value: 0 },
            ];

        const outputMix = dashboardOverviewPayload?.outputMix?.length
            ? dashboardOverviewPayload.outputMix
            : [
                { label: 'No Output', completed: 0, inProgress: 0, atRisk: 0 },
            ];

        drawLineChart(
            trendCanvas,
            trend.map((item) => item.label),
            trend.map((item) => Number(item.value || 0)),
            '#3b82f6'
        );

        drawGroupedBarChart(
            outputCanvas,
            outputMix.map((item) => item.label),
            outputMix.map((item) => Number(item.completed || 0)),
            outputMix.map((item) => Number(item.inProgress || 0)),
            outputMix.map((item) => Number(item.atRisk || 0))
        );
    };

    paintCharts();
    window.addEventListener('resize', paintCharts);

    return {
        repaint: paintCharts,
    };
}

function renderStatusBadge(status) {
    const normalized = String(status || '').toLowerCase();
    let tone = 'border-sky-500/40 bg-sky-500/10 text-sky-200';

    if (normalized.includes('complete') || normalized.includes('done')) {
        tone = 'border-emerald-500/40 bg-emerald-500/10 text-emerald-200';
    } else if (normalized.includes('risk') || normalized.includes('delay') || normalized.includes('pending')) {
        tone = 'border-rose-500/40 bg-rose-500/10 text-rose-200';
    } else if (normalized.includes('progress') || normalized.includes('ongoing') || normalized.includes('started')) {
        tone = 'border-amber-500/40 bg-amber-500/10 text-amber-200';
    }

    return `<span class="rounded-full border px-2 py-1 text-xs ${tone}">${escapeHtml(status || 'Unknown')}</span>`;
}

function renderDashboardOverview(payload, chartController) {
    dashboardOverviewPayload = payload || null;

    const summary = payload?.summary || {};
    const summaryMappings = [
        ['summary-total-activities', summary.totalActivities ?? 0],
        ['summary-completed', summary.completed ?? 0],
        ['summary-in-progress', summary.inProgress ?? 0],
        ['summary-at-risk', summary.atRisk ?? 0],
        ['data-ops-imports', payload?.dataOps?.imports ?? 0],
        ['data-ops-worksheets', payload?.dataOps?.worksheets ?? 0],
        ['data-ops-loaded', payload?.dataOps?.loadedBatches ?? 0],
        ['data-ops-freshness', payload?.dataOps?.freshness || 'Not synced'],
    ];

    summaryMappings.forEach(([id, value]) => {
        const element = document.getElementById(id);
        if (element) {
            element.textContent = String(value);
        }
    });

    const totalActivities = Number(summary.totalActivities || 0);
    const completionRate = totalActivities ? Math.round((Number(summary.completed || 0) / totalActivities) * 100) : 0;
    const inProgressRate = totalActivities ? Math.round((Number(summary.inProgress || 0) / totalActivities) * 100) : 0;
    const atRiskRate = totalActivities ? Math.round((Number(summary.atRisk || 0) / totalActivities) * 100) : 0;

    const noteMappings = [
        ['summary-total-activities-note', `${payload?.dataOps?.records ?? 0} live workplan records in the reporting store`],
        ['summary-completed-note', `${completionRate}% completion rate`],
        ['summary-in-progress-note', `${inProgressRate}% of activities are still moving`],
        ['summary-at-risk-note', `${atRiskRate}% currently require immediate attention`],
        ['data-ops-imports-note', `${payload?.dataOps?.imports ?? 0} completed workbook import batch(es)`],
        ['data-ops-worksheets-note', `${payload?.dataOps?.worksheets ?? 0} worksheet selections tracked`],
        ['data-ops-loaded-note', `${payload?.dataOps?.loadedBatches ?? 0} successful refresh cycle(s)`],
    ];

    noteMappings.forEach(([id, value]) => {
        const element = document.getElementById(id);
        if (element) {
            element.textContent = value;
        }
    });

    const recentActivitiesBody = document.getElementById('recent-activities-body');
    if (recentActivitiesBody) {
        const rows = payload?.recentActivities || [];
        recentActivitiesBody.innerHTML = rows.length
            ? rows.map((item) => `
                <tr>
                    <td class="px-4 py-3">${escapeHtml(item.output)}</td>
                    <td class="px-4 py-3">${escapeHtml(item.activity)}</td>
                    <td class="px-4 py-3">${renderStatusBadge(item.status)}</td>
                    <td class="px-4 py-3">${escapeHtml(item.timeline)}</td>
                </tr>
            `).join('')
                : '<tr><td colspan="4" class="px-4 py-6 text-center text-sm text-slate-400">No recent activity rows are available for the current live dataset.</td></tr>';
    }

    const nextStepsWrap = document.getElementById('recommended-next-steps');
    if (nextStepsWrap) {
        const items = payload?.nextSteps || [];
        nextStepsWrap.innerHTML = items.length
            ? items.map((item) => `
                <article class="rounded-2xl border border-white/10 bg-white/[0.04] p-4">
                    <p class="text-xs uppercase tracking-[0.2em] text-brand-200">${escapeHtml(item.priority)}</p>
                    <p class="mt-2 text-sm font-medium text-white">${escapeHtml(item.title)}</p>
                    <p class="mt-2 text-sm text-slate-200">${escapeHtml(item.description)}</p>
                </article>
            `).join('')
                : '<article class="rounded-2xl border border-white/10 bg-white/[0.04] p-4"><p class="text-xs uppercase tracking-[0.2em] text-brand-200">Live Mode</p><p class="mt-2 text-sm text-slate-200">Import workbook data to receive follow-up guidance generated from the live reporting store.</p></article>';
    }

    const distributionWrap = document.getElementById('data-ops-distribution');
    if (distributionWrap) {
        const items = payload?.dataOps?.distribution || [];
        const colors = ['bg-brand-500', 'bg-cyan-500', 'bg-emerald-500', 'bg-violet-500', 'bg-amber-500'];
        distributionWrap.innerHTML = items.length
            ? items.map((item, index) => `
                <div>
                    <div class="mb-1 flex items-center justify-between text-sm"><span class="text-slate-200">${escapeHtml(item.label)}</span><span class="text-slate-400">${escapeHtml(item.percentage)}%</span></div>
                    <div class="h-2 rounded-full bg-slate-800"><div class="h-2 rounded-full ${colors[index % colors.length]}" style="width: ${Number(item.percentage || 0)}%"></div></div>
                </div>
            `).join('')
                : '<div><div class="mb-1 flex items-center justify-between text-sm"><span class="text-slate-200">Awaiting output distribution data</span><span class="text-slate-400">0%</span></div><div class="h-2 rounded-full bg-slate-800"><div class="h-2 w-0 rounded-full bg-brand-500"></div></div></div>';
    }

    const guidanceWrap = document.getElementById('data-ops-guidance');
    if (guidanceWrap) {
        const freshness = payload?.dataOps?.freshness || 'No completed import recorded yet.';
        guidanceWrap.innerHTML = `
            <article class="rounded-2xl border border-white/10 bg-white/[0.04] p-4">
                <p class="text-xs uppercase tracking-[0.2em] text-brand-200">Latest Sync</p>
                <p class="mt-2 text-sm text-slate-200">${escapeHtml(freshness)}</p>
            </article>
            <article class="rounded-2xl border border-white/10 bg-white/[0.04] p-4">
                <p class="text-xs uppercase tracking-[0.2em] text-cyan-200">Report Generator</p>
                <p class="mt-2 text-sm text-slate-200">Every workbook upload stores parsed rows in the reporting database and refreshes the dashboard metrics.</p>
            </article>
            <article class="rounded-2xl border border-white/10 bg-white/[0.04] p-4">
                <p class="text-xs uppercase tracking-[0.2em] text-emerald-200">Operational Advice</p>
                <p class="mt-2 text-sm text-slate-200">Use the master plan workspace to update records directly against the live activity store.</p>
            </article>
        `;
    }

    chartController?.repaint?.();
}

function setupLiveDashboard(chartController) {
    const loadDashboard = async () => {
        try {
            const response = await fetch('/api/dashboard/overview');
            const payload = await parseJsonResponse(response, 'Dashboard data could not be loaded because the server returned HTML instead of JSON.');
            if (!response.ok) {
                throw new Error(payload.error || 'Unable to load dashboard overview.');
            }
            renderDashboardOverview(payload, chartController);
        } catch (error) {
            console.error(error);
            renderDashboardOverview(null, chartController);
        }
    };

    loadDashboard();

    return {
        reload: loadDashboard,
    };
}

function setupReportGenerator() {
    const form = document.getElementById('generator-form');
    const feedback = document.getElementById('feedback');
    const submitButton = document.getElementById('submit-button');
    const workbookInput = document.getElementById('workbook');
    const worksheetSelect = document.getElementById('worksheet_name');
    const worksheetHelp = document.getElementById('worksheet_help');
    const summaryPanel = document.getElementById('summary-panel');
    const reportsPanel = document.getElementById('reports-panel');
    const emptyPanel = document.getElementById('empty-panel');
    const summaryCaption = document.getElementById('summary-caption');
    const templateSections = document.getElementById('template-sections');
    const summaryMetrics = document.getElementById('summary-metrics');
    const reportTabs = document.getElementById('report-tabs');
    const reportContent = document.getElementById('report-content');

    if (!form || !feedback || !submitButton || !workbookInput || !worksheetSelect || !worksheetHelp || !summaryPanel || !reportsPanel || !emptyPanel || !summaryCaption || !templateSections || !summaryMetrics || !reportTabs || !reportContent) {
        return;
    }

    const showFeedback = (message, tone = 'info') => {
        const tones = {
            info: 'border-brand-500/40 bg-brand-500/10 text-brand-100',
            success: 'border-emerald-500/40 bg-emerald-500/10 text-emerald-100',
            error: 'border-rose-500/40 bg-rose-500/10 text-rose-100'
        };

        feedback.className = `mt-4 rounded-2xl border px-4 py-3 text-sm ${tones[tone] || tones.info}`;
        feedback.textContent = message;
        feedback.classList.remove('hidden');
    };

    const hideFeedback = () => {
        feedback.classList.add('hidden');
    };

    const getPendingEditCount = () => {
        let count = 0;
        state.pendingEdits.forEach((entry) => {
            count += Object.keys(entry.values || {}).length;
        });
        return count;
    };

    const updateBatchControls = () => {
        const canUpdate = Boolean(state.payload?.permissions?.canUpdate);
        const pendingCount = getPendingEditCount();
        const hasPending = pendingCount > 0;

        batchSaveButton.disabled = !canUpdate || !hasPending || state.isSavingBatch;
        discardButton.disabled = !canUpdate || !hasPending || state.isSavingBatch;
        batchSaveButton.textContent = state.isSavingBatch
            ? 'Saving…'
            : `Save Changes (${pendingCount})`;

        unsavedCount.textContent = hasPending
            ? `${pendingCount} unsaved inline ${pendingCount === 1 ? 'edit' : 'edits'}`
            : 'No unsaved edits';
    };

    const getPendingCellValue = (rowNumber, key) => {
        const entry = state.pendingEdits.get(String(rowNumber));
        if (!entry || !entry.values) return undefined;
        if (!Object.prototype.hasOwnProperty.call(entry.values, key)) return undefined;
        return entry.values[key];
    };

    const clearPendingRow = (rowNumber) => {
        state.pendingEdits.delete(String(rowNumber));
        updateBatchControls();
    };

    const stagePendingEdit = ({ rowNumber, key, oldValue, newValue }) => {
        const rowKey = String(rowNumber);
        const entry = state.pendingEdits.get(rowKey) || { original: {}, values: {} };

        if (!Object.prototype.hasOwnProperty.call(entry.original, key)) {
            entry.original[key] = String(oldValue ?? '');
        }

        const originalValue = String(entry.original[key] ?? '');
        const nextValue = String(newValue ?? '');

        if (nextValue === originalValue) {
            delete entry.values[key];
        } else {
            entry.values[key] = nextValue;
        }

        if (Object.keys(entry.values).length === 0) {
            state.pendingEdits.delete(rowKey);
        } else {
            state.pendingEdits.set(rowKey, entry);
        }

        updateBatchControls();
    };

    const applyPendingEditsToPayloadRecords = () => {
        const records = state.payload?.records || [];
        records.forEach((record) => {
            const entry = state.pendingEdits.get(String(record.rowNumber));
            if (!entry || !entry.values) return;
            Object.entries(entry.values).forEach(([key, value]) => {
                record.values[key] = value;
            });
        });
    };

    const resetWorksheetOptions = (message = 'Upload a workbook to load its worksheets') => {
        worksheetSelect.innerHTML = `<option value="">${escapeHtml(message)}</option>`;
        worksheetSelect.disabled = true;
        worksheetHelp.textContent = 'The workbook sheet list will appear here automatically after upload.';
    };

    const normalizeWorksheetOption = (sheet, index) => {
        if (typeof sheet === 'string') {
            return {
                name: sheet,
                displayName: sheet,
                recommended: false,
                selected: false,
                position: index
            };
        }

        return {
            name: sheet?.name || '',
            displayName: sheet?.displayName || sheet?.name || '',
            recommended: Boolean(sheet?.recommended),
            selected: Boolean(sheet?.selected),
            position: sheet?.position ?? index
        };
    };

    const renderWorksheetOptions = (availableSheets = [], selectedSheet = '') => {
        const options = availableSheets
            .map(normalizeWorksheetOption)
            .filter((sheet) => sheet.name);

        if (!options.length) {
            resetWorksheetOptions('No worksheets were detected in the uploaded workbook');
            return;
        }

        worksheetSelect.innerHTML = options.map((sheet) => `
            <option value="${escapeHtml(sheet.name)}">${escapeHtml(sheet.displayName)}</option>
        `).join('');

        worksheetSelect.disabled = false;
        const recommendedOption = options.find((sheet) => sheet.recommended);
        const selectedOption = options.find((sheet) => sheet.name === selectedSheet);
        const activeOption = selectedOption || recommendedOption || options[0];

        worksheetSelect.value = activeOption.name;

        const recommendationText = recommendedOption
            ? ` Recommended: ${recommendedOption.displayName}.`
            : '';

        worksheetHelp.textContent = `Loaded ${options.length} worksheet${options.length === 1 ? '' : 's'}.${recommendationText}`;
    };

    const inspectWorkbookSheets = async (file) => {
        if (!file) {
            resetWorksheetOptions();
            return;
        }

        const formData = new FormData();
        formData.append('workbook', file);
        formData.append('preferred_name', worksheetSelect.value || DEFAULT_WORKSHEET_PREFERENCE);

        const response = await fetch('/api/workbook/sheets', {
            method: 'POST',
            body: formData
        });

        const payload = await parseJsonResponse(response, 'Workbook inspection failed because the server returned an HTML error page.');
        if (!response.ok) {
            throw new Error(payload.error || 'Unable to inspect workbook worksheets.');
        }

        renderWorksheetOptions(payload.availableSheets || [], payload.selectedSheet || '');
    };

    const metricCard = (label, value) => `
        <article class="rounded-2xl border border-white/10 bg-white/5 p-4">
            <p class="text-xs uppercase tracking-[0.2em] text-slate-400">${label}</p>
            <p class="mt-3 text-2xl font-semibold text-white">${value}</p>
        </article>
    `;

    const renderMetrics = (summary) => {
        summaryMetrics.innerHTML = [
            metricCard('ODMs', summary.odm_count ?? 0),
            metricCard('Activities', summary.total_activities ?? 0),
            metricCard('Completed', summary.completed ?? 0),
            metricCard('In Progress', summary.in_progress ?? 0),
            metricCard('At Risk', summary.at_risk ?? 0)
        ].join('');
    };

    const renderSection = (section) => {
        const content = Array.isArray(section.content) ? section.content : [];
        const blocks = content.map((block) => {
            if (typeof block === 'string') {
                return `<p class="text-sm leading-7 text-slate-300">${escapeHtml(block)}</p>`;
            }

            const items = (block.items || []).map((item) => `
                <li class="rounded-xl border border-white/10 bg-white/[0.03] p-4">
                    <div class="flex flex-col gap-2 sm:flex-row sm:items-start sm:justify-between">
                        <div>
                            <h5 class="font-medium text-white">${escapeHtml(item.activity)}</h5>
                            <p class="mt-1 text-sm text-slate-300">${escapeHtml(item.notes || 'No narrative captured.')}</p>
                        </div>
                        <div class="flex shrink-0 flex-col items-start gap-2 sm:items-end">
                            <span class="rounded-full border border-brand-500/30 bg-brand-500/10 px-3 py-1 text-xs font-medium text-brand-100">${escapeHtml(item.status || 'Unknown')}</span>
                            ${item.timeline ? `<span class="text-xs text-slate-400">${escapeHtml(item.timeline)}</span>` : ''}
                        </div>
                    </div>
                </li>
            `).join('');

            return `
                <div class="space-y-3 rounded-2xl border border-white/10 bg-slate-950/40 p-4">
                    <h4 class="text-sm font-semibold uppercase tracking-[0.18em] text-brand-100">${escapeHtml(block.heading || 'Details')}</h4>
                    <ul class="space-y-3">${items}</ul>
                </div>
            `;
        }).join('');

        return `
            <section class="rounded-2xl border border-white/10 bg-slate-950/40 p-5">
                <h3 class="text-lg font-semibold text-white">${escapeHtml(section.title)}</h3>
                <div class="mt-4 space-y-4">${blocks}</div>
            </section>
        `;
    };

    const exportDocx = async (title, report) => {
        const response = await fetch('/api/export/docx', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ title, report })
        });

        if (!response.ok) {
            const payload = await response.json().catch(() => ({ error: 'Export failed.' }));
            throw new Error(payload.error || 'Export failed.');
        }

        const blob = await response.blob();
        const url = URL.createObjectURL(blob);
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = `${title.replace(/[^a-z0-9_-]+/gi, '-')}.docx`;
        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();
        URL.revokeObjectURL(url);
    };

    const exportPdf = async (title, report) => {
        const response = await fetch('/api/export/pdf', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ title, report })
        });

        if (!response.ok) {
            const payload = await response.json().catch(() => ({ error: 'Export failed.' }));
            throw new Error(payload.error || 'Export failed.');
        }

        const blob = await response.blob();
        const url = URL.createObjectURL(blob);
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = `${title.replace(/[^a-z0-9_-]+/gi, '-')}.pdf`;
        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();
        URL.revokeObjectURL(url);
    };

    const renderReport = (title, report) => {
        const sectionMarkup = (report.sections || []).map(renderSection).join('');
        reportContent.innerHTML = `
            <article class="space-y-6">
                <header class="rounded-2xl border border-white/10 bg-white/[0.04] p-5">
                    <div class="flex flex-col gap-4 lg:flex-row lg:items-start lg:justify-between">
                        <div>
                            <p class="text-xs uppercase tracking-[0.2em] text-brand-200">Generated report</p>
                            <h2 class="mt-2 text-2xl font-semibold text-white">${escapeHtml(title)}</h2>
                            <p class="mt-3 text-sm leading-7 text-slate-300">${escapeHtml(report.subtitle || '')}</p>
                        </div>
                        <div class="flex flex-wrap gap-3">
                            <button id="export-report-docx" class="inline-flex items-center justify-center rounded-2xl border border-brand-500/40 bg-brand-500/10 px-4 py-3 text-sm font-semibold text-brand-100 transition hover:bg-brand-500/20">Export DOCX</button>
                            <button id="export-report-pdf" class="inline-flex items-center justify-center rounded-2xl border border-cyan-500/40 bg-cyan-500/10 px-4 py-3 text-sm font-semibold text-cyan-100 transition hover:bg-cyan-500/20">Export PDF</button>
                        </div>
                    </div>
                </header>

                <div class="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
                    ${metricCard('Activities', report.metrics?.total_activities ?? 0)}
                    ${metricCard('Completed', report.metrics?.completed ?? 0)}
                    ${metricCard('In Progress', report.metrics?.in_progress ?? 0)}
                    ${metricCard('At Risk', report.metrics?.at_risk ?? 0)}
                </div>

                ${sectionMarkup}
            </article>
        `;

        document.getElementById('export-report-docx')?.addEventListener('click', async () => {
            try {
                await exportDocx(title, report);
                showFeedback(`Exported ${title} as a Word document.`, 'success');
            } catch (error) {
                showFeedback(error.message, 'error');
            }
        });

        document.getElementById('export-report-pdf')?.addEventListener('click', async () => {
            try {
                await exportPdf(title, report);
                showFeedback(`Exported ${title} as a PDF document.`, 'success');
            } catch (error) {
                showFeedback(error.message, 'error');
            }
        });
    };

    const activateTab = (key) => {
        if (!lastPayload) return;

        const tabs = [...reportTabs.querySelectorAll('button[data-report-key]')];
        tabs.forEach((button) => {
            const active = button.dataset.reportKey === key;
            button.className = active
                ? 'rounded-2xl bg-brand-600 px-4 py-2 text-sm font-semibold text-white'
                : 'rounded-2xl border border-white/10 bg-white/5 px-4 py-2 text-sm font-medium text-slate-300 transition hover:bg-white/10';
        });

        if (key === 'consolidated') {
            renderReport(lastPayload.consolidated.title, lastPayload.consolidated);
            return;
        }

        const report = lastPayload.individual[key];
        if (!report) return;
        renderReport(report.title, report);
    };

    const renderTabs = (payload) => {
        const buttons = [`
            <button data-report-key="consolidated" class="rounded-2xl bg-brand-600 px-4 py-2 text-sm font-semibold text-white">Consolidated</button>
        `];

        Object.keys(payload.individual || {}).forEach((odm) => {
            buttons.push(`
                <button data-report-key="${escapeHtml(odm)}" class="rounded-2xl border border-white/10 bg-white/5 px-4 py-2 text-sm font-medium text-slate-300 transition hover:bg-white/10">${escapeHtml(odm)}</button>
            `);
        });

        reportTabs.innerHTML = buttons.join('');
        [...reportTabs.querySelectorAll('button[data-report-key]')].forEach((button) => {
            button.addEventListener('click', () => activateTab(button.dataset.reportKey));
        });
    };

    workbookInput.addEventListener('change', async () => {
        hideFeedback();

        try {
            await inspectWorkbookSheets(workbookInput.files?.[0]);
        } catch (error) {
            resetWorksheetOptions('Unable to load worksheets from this workbook');
            showFeedback(error.message, 'error');
        }
    });

    form.addEventListener('submit', async (event) => {
        event.preventDefault();
        hideFeedback();

        if (!workbookInput.files?.length) {
            showFeedback('Please upload an Excel workbook first.', 'error');
            return;
        }

        if (worksheetSelect.disabled || !worksheetSelect.value) {
            showFeedback('Please choose a worksheet from the uploaded workbook before generating the report.', 'error');
            return;
        }

        submitButton.disabled = true;
        submitButton.textContent = 'Generating…';

        try {
            const formData = new FormData(form);
            const response = await fetch('/api/generate', {
                method: 'POST',
                body: formData
            });

            const payload = await parseJsonResponse(response, 'Report generation failed because the server returned an HTML error page.');
            if (!response.ok) {
                throw new Error(payload.error || 'Unable to generate the report.');
            }

            lastPayload = payload;
            emptyPanel.classList.add('hidden');
            summaryPanel.classList.remove('hidden');
            reportsPanel.classList.remove('hidden');

            renderWorksheetOptions(payload.availableSheets || [], payload.selectedSheet || worksheetSelect.value);

            const activeWorksheetLabel = (payload.availableSheets || [])
                .map(normalizeWorksheetOption)
                .find((sheet) => sheet.name === payload.selectedSheet)?.displayName || payload.selectedSheet;

            summaryCaption.textContent = `Worksheet “${activeWorksheetLabel}” matched successfully. ${payload.recordsDetected} rows were converted into report records across ${payload.summary.odm_count} ODM group(s).`;
            templateSections.textContent = (payload.templateSections || []).join(' • ');
            renderMetrics(payload.summary);
            renderTabs(payload);

            const mode = new FormData(form).get('report_mode');
            if (mode === 'consolidated') {
                activateTab('consolidated');
            } else if (mode === 'individual') {
                const firstODM = Object.keys(payload.individual || {})[0] || 'consolidated';
                activateTab(firstODM);
            } else {
                activateTab('consolidated');
            }

            showFeedback('Dynamic monthly progress reports generated successfully.', 'success');
            window.liveDashboardController?.reload?.();
        } catch (error) {
            showFeedback(error.message, 'error');
        } finally {
            submitButton.disabled = false;
            submitButton.textContent = 'Generate dynamic report';
        }
    });
}

function setupMasterPlanCrud() {
    const fileSelect = document.getElementById('mp-file-select');
    const sheetSelect = document.getElementById('mp-sheet-select');
    const roleSelect = document.getElementById('mp-role-select');
    const refreshButton = document.getElementById('mp-refresh-btn');
    const addButton = document.getElementById('mp-add-btn');
    const batchSaveButton = document.getElementById('mp-batch-save-btn');
    const discardButton = document.getElementById('mp-discard-btn');
    const unsavedCount = document.getElementById('mp-unsaved-count');
    const searchInput = document.getElementById('mp-search-input');
    const tableHead = document.getElementById('mp-table-head');
    const tableBody = document.getElementById('mp-table-body');
    const summaryCards = document.getElementById('mp-summary-cards');
    const pinControls = document.getElementById('mp-pin-controls');
    const pageSizeSelect = document.getElementById('mp-page-size');
    const prevPageButton = document.getElementById('mp-prev-page');
    const nextPageButton = document.getElementById('mp-next-page');
    const pageInfo = document.getElementById('mp-page-info');
    const feedback = document.getElementById('mp-feedback');
    const emptyState = document.getElementById('mp-empty-state');
    const modal = document.getElementById('mp-modal');
    const modalTitle = document.getElementById('mp-modal-title');
    const modalForm = document.getElementById('mp-form');
    const modalFields = document.getElementById('mp-form-fields');
    const closeModalButton = document.getElementById('mp-close-modal');
    const cancelModalButton = document.getElementById('mp-cancel-btn');
    const saveButton = document.getElementById('mp-save-btn');

    if (!fileSelect || !sheetSelect || !roleSelect || !refreshButton || !addButton || !batchSaveButton || !discardButton || !unsavedCount || !searchInput || !tableHead || !tableBody || !summaryCards || !pinControls || !pageSizeSelect || !prevPageButton || !nextPageButton || !pageInfo || !feedback || !emptyState || !modal || !modalTitle || !modalForm || !modalFields || !closeModalButton || !cancelModalButton || !saveButton) {
        return null;
    }

    const state = {
        payload: null,
        mode: 'create',
        editingRow: null,
        loaded: false,
        page: 1,
        pageSize: Number(pageSizeSelect.value || 25),
        searchTerm: '',
        role: roleSelect.value || 'editor',
        pinKeys: new Set(),
        searchDebounceId: null,
        pendingEdits: new Map(),
        isSavingBatch: false,
    };

    const feedbackToneClass = {
        info: 'border-brand-500/40 bg-brand-500/10 text-brand-100',
        success: 'border-emerald-500/40 bg-emerald-500/10 text-emerald-100',
        error: 'border-rose-500/40 bg-rose-500/10 text-rose-100',
    };

    const showFeedback = (message, tone = 'info') => {
        feedback.className = `mt-4 rounded-2xl border px-4 py-3 text-sm ${feedbackToneClass[tone] || feedbackToneClass.info}`;
        feedback.textContent = message;
        feedback.classList.remove('hidden');
    };

    const hideFeedback = () => {
        feedback.classList.add('hidden');
    };

    const requestWithRole = async (url, options = {}) => {
        const headers = new Headers(options.headers || {});
        headers.set('X-User-Role', state.role);

        const response = await fetch(url, {
            ...options,
            headers,
        });

        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            throw new Error(payload.error || 'Master plan request failed.');
        }
        return payload;
    };

    const renderFileOptions = (files, selectedFile) => {
        const rows = Array.isArray(files) ? files : [];
        if (!rows.length) {
            fileSelect.innerHTML = '<option value="">No workbook files found</option>';
            fileSelect.disabled = true;
            return;
        }

        fileSelect.disabled = false;
        fileSelect.innerHTML = rows
            .map((file) => {
                const name = typeof file === 'string' ? file : file?.name;
                const label = typeof file === 'string' ? file : file?.displayName || file?.name;
                if (!name) return '';
                return `<option value="${escapeHtml(name)}">${escapeHtml(label)}</option>`;
            })
            .join('');

        if (selectedFile) {
            fileSelect.value = selectedFile;
        }
    };

    const renderSheetOptions = (sheets, selectedSheet) => {
        const rows = Array.isArray(sheets) ? sheets : [];
        if (!rows.length) {
            sheetSelect.innerHTML = '<option value="">No worksheets available</option>';
            sheetSelect.disabled = true;
            return;
        }

        sheetSelect.disabled = false;
        sheetSelect.innerHTML = rows
            .map((sheet) => {
                const name = typeof sheet === 'string' ? sheet : sheet?.name;
                const label = typeof sheet === 'string' ? sheet : sheet?.displayName || sheet?.name;
                if (!name) return '';
                return `<option value="${escapeHtml(name)}">${escapeHtml(label)}</option>`;
            })
            .join('');

        if (selectedSheet) {
            sheetSelect.value = selectedSheet;
        }
    };

    const summaryCard = (label, value) => `
        <article class="rounded-2xl border border-white/10 bg-white/5 p-4">
            <p class="text-xs uppercase tracking-[0.2em] text-slate-400">${escapeHtml(label)}</p>
            <p class="mt-3 text-2xl font-semibold text-white">${escapeHtml(value)}</p>
        </article>
    `;

    const renderSummaryCards = (summary = {}) => {
        summaryCards.innerHTML = [
            summaryCard('Total Records', summary.totalRecords ?? 0),
            summaryCard('Filtered', summary.filteredRecords ?? summary.totalRecords ?? 0),
            summaryCard('Columns', summary.columnCount ?? 0),
            summaryCard('Header Row', summary.headerRow ?? '-'),
            summaryCard('Sheets', summary.sheetCount ?? 0),
            summaryCard('Role', state.payload?.permissions?.roleLabel || state.role),
        ].join('');
    };

    const getHeaderOrder = () => state.payload?.headers || [];

    const ensureDefaultPinnedColumns = () => {
        const headers = getHeaderOrder();
        if (!headers.length) {
            state.pinKeys = new Set();
            return;
        }

        const allowedKeys = new Set(headers.map((h) => h.key));
        state.pinKeys = new Set([...state.pinKeys].filter((key) => allowedKeys.has(key)));

        if (state.pinKeys.size) {
            return;
        }

        const defaults = headers
            .filter((h) => /^(no|no_|no__)|activity|task/i.test(h.key) || /no\.?|activity|task/i.test(h.label))
            .slice(0, 2)
            .map((h) => h.key);

        if (!defaults.length) {
            defaults.push(headers[0].key);
            if (headers[1]) defaults.push(headers[1].key);
        }

        state.pinKeys = new Set(defaults.slice(0, 2));
    };

    const renderPinControls = () => {
        const headers = getHeaderOrder();
        ensureDefaultPinnedColumns();

        pinControls.innerHTML = headers
            .map((header) => {
                const pinned = state.pinKeys.has(header.key);
                const base = 'rounded-xl border px-3 py-2 text-xs font-semibold transition';
                const tone = pinned
                    ? 'border-brand-500/50 bg-brand-500/20 text-brand-100'
                    : 'border-white/15 bg-white/5 text-slate-300 hover:bg-white/10';
                return `<button type="button" data-pin-key="${escapeHtml(header.key)}" class="${base} ${tone}">${pinned ? '📌' : '📍'} ${escapeHtml(header.label)}</button>`;
            })
            .join('');
    };

    const getPinnedIndices = () => {
        const headers = getHeaderOrder();
        return headers
            .map((header, index) => ({ key: header.key, index }))
            .filter((entry) => state.pinKeys.has(entry.key))
            .map((entry) => entry.index);
    };

    const applyPinnedColumns = () => {
        const pinnedIndices = getPinnedIndices();
        const allHeaderCells = [...tableHead.querySelectorAll('th[data-col-index]')];
        const rowElements = [...tableBody.querySelectorAll('tr')];
        const actionHeaderCell = tableHead.querySelector('th[data-actions-col="1"]');

        allHeaderCells.forEach((th) => {
            th.style.position = '';
            th.style.left = '';
            th.style.zIndex = '';
            th.style.background = '';
        });

        if (actionHeaderCell) {
            actionHeaderCell.style.position = '';
            actionHeaderCell.style.right = '';
            actionHeaderCell.style.left = '';
            actionHeaderCell.style.zIndex = '';
            actionHeaderCell.style.background = '';
        }

        rowElements.forEach((row) => {
            [...row.querySelectorAll('td[data-col-index]')].forEach((td) => {
                td.style.position = '';
                td.style.left = '';
                td.style.zIndex = '';
                td.style.background = '';
            });

            const actionCell = row.querySelector('td[data-actions-col="1"]');
            if (actionCell) {
                actionCell.style.position = '';
                actionCell.style.right = '';
                actionCell.style.left = '';
                actionCell.style.zIndex = '';
                actionCell.style.background = '';
            }
        });

        if (actionHeaderCell) {
            actionHeaderCell.style.position = 'sticky';
            actionHeaderCell.style.right = '0px';
            actionHeaderCell.style.zIndex = '7';
            actionHeaderCell.style.background = '#0f172acc';
        }

        rowElements.forEach((row) => {
            const actionCell = row.querySelector('td[data-actions-col="1"]');
            if (!actionCell) return;
            actionCell.style.position = 'sticky';
            actionCell.style.right = '0px';
            actionCell.style.zIndex = '6';
            actionCell.style.background = '#0f172a';
        });

        if (!pinnedIndices.length) return;

        let leftOffset = 0;
        pinnedIndices.forEach((index) => {
            const th = tableHead.querySelector(`th[data-col-index="${index}"]`);
            if (!th) return;

            const width = Math.max(th.getBoundingClientRect().width, 120);

            th.style.position = 'sticky';
            th.style.left = `${leftOffset}px`;
            th.style.zIndex = '6';
            th.style.background = '#0f172acc';

            rowElements.forEach((row) => {
                const td = row.querySelector(`td[data-col-index="${index}"]`);
                if (!td) return;
                td.style.position = 'sticky';
                td.style.left = `${leftOffset}px`;
                td.style.zIndex = '5';
                td.style.background = '#0f172a';
            });

            leftOffset += width;
        });
    };

    const setPaginationUi = () => {
        const pagination = state.payload?.pagination || { page: 1, totalPages: 1, hasPrevious: false, hasNext: false };
        pageInfo.textContent = `Page ${pagination.page} of ${pagination.totalPages}`;
        prevPageButton.disabled = !pagination.hasPrevious;
        nextPageButton.disabled = !pagination.hasNext;
        prevPageButton.classList.toggle('opacity-50', !pagination.hasPrevious);
        nextPageButton.classList.toggle('opacity-50', !pagination.hasNext);
        pageSizeSelect.value = String(pagination.pageSize || state.pageSize);
    };

    const setCrudGuardrailsUi = () => {
        const permissions = state.payload?.permissions || {};

        addButton.disabled = !permissions.canCreate;
        addButton.classList.toggle('opacity-50', !permissions.canCreate);
        addButton.title = permissions.canCreate ? 'Add a new activity' : 'Create is restricted for your role';

        if (!permissions.canDelete && permissions.deleteDeniedReason) {
            showFeedback(permissions.deleteDeniedReason, 'info');
        }

        updateBatchControls();
    };

    const renderTable = () => {
        const headers = state.payload?.headers || [];
        const records = state.payload?.records || [];
        const canUpdate = Boolean(state.payload?.permissions?.canUpdate);
        const canDelete = Boolean(state.payload?.permissions?.canDelete);

        const headerCells = headers
            .map((header, index) => {
                const pinned = state.pinKeys.has(header.key);
                return `<th data-col-index="${index}" class="px-3 py-3 text-left text-xs font-semibold uppercase tracking-[0.12em] text-slate-400 ${pinned ? 'ring-1 ring-inset ring-brand-500/20' : ''}">${escapeHtml(header.label)} ${pinned ? '<span class="ml-1 text-brand-200">📌</span>' : ''}</th>`;
            })
            .join('');

        tableHead.innerHTML = `
            <tr>
                ${headerCells}
                <th data-actions-col="1" class="px-3 py-3 text-right text-xs font-semibold uppercase tracking-[0.12em] text-slate-400">Actions</th>
            </tr>
        `;

        tableBody.innerHTML = records
            .map((record) => {
                const cells = headers
                    .map((header, index) => {
                        const pendingValue = getPendingCellValue(record.rowNumber, header.key);
                        const value = pendingValue ?? record.values?.[header.key] ?? '';
                        const isPending = pendingValue !== undefined;
                        return `
                            <td data-col-index="${index}" class="px-3 py-3 align-top text-sm text-slate-200">
                                <div
                                    class="mp-inline-cell max-w-xs break-words rounded-lg px-1 py-1 ${canUpdate ? 'cursor-text hover:bg-white/5' : ''} ${isPending ? 'ring-1 ring-inset ring-amber-400/40 bg-amber-500/10' : ''}"
                                    data-row="${record.rowNumber}"
                                    data-key="${escapeHtml(header.key)}"
                                    data-editable="${canUpdate ? '1' : '0'}"
                                    data-value="${escapeHtml(value)}"
                                    title="${canUpdate ? 'Double-click to edit' : 'Editing disabled for current role'}"
                                >${escapeHtml(value || '—')}${isPending ? ' <span class="text-xs text-amber-300">• pending</span>' : ''}</div>
                            </td>
                        `;
                    })
                    .join('');

                return `
                    <tr>
                        ${cells}
                        <td data-actions-col="1" class="px-3 py-3 text-right">
                            <div class="inline-flex items-center gap-2">
                                <button type="button" data-mp-action="edit" data-row="${record.rowNumber}" class="rounded-xl border border-cyan-500/40 bg-cyan-500/10 px-3 py-1 text-xs font-semibold text-cyan-100 transition hover:bg-cyan-500/20 ${canUpdate ? '' : 'opacity-50'}" ${canUpdate ? '' : 'disabled'}>Edit</button>
                                <button type="button" data-mp-action="delete" data-row="${record.rowNumber}" class="rounded-xl border border-rose-500/40 bg-rose-500/10 px-3 py-1 text-xs font-semibold text-rose-100 transition hover:bg-rose-500/20 ${canDelete ? '' : 'opacity-50'}" ${canDelete ? '' : 'disabled'}>Delete</button>
                            </div>
                        </td>
                    </tr>
                `;
            })
            .join('');

        emptyState.classList.toggle('hidden', records.length > 0);

        requestAnimationFrame(() => applyPinnedColumns());
        updateBatchControls();
    };

    const closeModal = () => {
        modal.classList.add('hidden');
        modal.classList.remove('flex');
        modalForm.reset();
    };

    const openModal = (mode, record = null) => {
        state.mode = mode;
        state.editingRow = record?.rowNumber || null;

        modalTitle.textContent = mode === 'edit' ? `Edit Activity (Row ${record.rowNumber})` : 'Add Master Plan Activity';
        saveButton.textContent = mode === 'edit' ? 'Update Activity' : 'Save Activity';

        const headers = state.payload?.headers || [];
        modalFields.innerHTML = headers
            .map((header) => {
                const value = record?.values?.[header.key] ?? '';
                const useTextarea = String(value || '').length > 80 || /activity|remark|note|description|output/i.test(header.key);

                if (useTextarea) {
                    return `
                        <label class="block text-sm">
                            <span class="mb-2 block font-medium text-slate-200">${escapeHtml(header.label)}</span>
                            <textarea data-mp-input-key="${escapeHtml(header.key)}" rows="3" class="w-full rounded-2xl border border-slate-700 bg-slate-950/70 px-3 py-2 text-sm text-slate-100 placeholder:text-slate-500 outline-none transition focus:border-brand-500">${escapeHtml(value)}</textarea>
                        </label>
                    `;
                }

                return `
                    <label class="block text-sm">
                        <span class="mb-2 block font-medium text-slate-200">${escapeHtml(header.label)}</span>
                        <input data-mp-input-key="${escapeHtml(header.key)}" type="text" value="${escapeHtml(value)}" class="w-full rounded-2xl border border-slate-700 bg-slate-950/70 px-3 py-2 text-sm text-slate-100 placeholder:text-slate-500 outline-none transition focus:border-brand-500" />
                    </label>
                `;
            })
            .join('');

        modal.classList.remove('hidden');
        modal.classList.add('flex');
    };

    const collectFormValues = () => {
        const inputs = [...modalFields.querySelectorAll('[data-mp-input-key]')];
        return inputs.reduce((acc, input) => {
            acc[input.getAttribute('data-mp-input-key')] = input.value ?? '';
            return acc;
        }, {});
    };

    const selectedFileAndSheet = () => ({
        fileName: fileSelect.value,
        sheetName: sheetSelect.value,
    });

    const loadRecords = async ({ resetPage = false } = {}) => {
        if (resetPage) {
            state.page = 1;
        }

        const fileName = fileSelect.value;
        const sheetName = sheetSelect.value;
        if (!fileName) {
            return;
        }

        const query = new URLSearchParams({
            file: fileName,
            sheet: sheetName || '',
            page: String(state.page),
            pageSize: String(state.pageSize),
            search: state.searchTerm,
            role: state.role,
        });

        const payload = await requestWithRole(`/api/master-plan/records?${query.toString()}`);
        state.payload = payload;
        applyPendingEditsToPayloadRecords();
        state.page = payload.pagination?.page || state.page;
        if (payload.permissions?.role && roleSelect.value !== payload.permissions.role) {
            roleSelect.value = payload.permissions.role;
            state.role = payload.permissions.role;
        }

        renderFileOptions(payload.files || [], payload.selectedFile);
        renderSheetOptions(payload.availableSheets || [], payload.selectedSheet);
        ensureDefaultPinnedColumns();
        renderPinControls();
        renderSummaryCards(payload.summary || {});
        renderTable();
        setPaginationUi();
        setCrudGuardrailsUi();
    };

    const ensureLoaded = async () => {
        if (state.loaded) {
            return;
        }

        hideFeedback();
        const query = new URLSearchParams({
            page: String(state.page),
            pageSize: String(state.pageSize),
            search: state.searchTerm,
            role: state.role,
        });
        const payload = await requestWithRole(`/api/master-plan/files?${query.toString()}`);
        state.payload = payload;
        applyPendingEditsToPayloadRecords();
        state.loaded = true;
        if (payload.permissions?.role && roleSelect.value !== payload.permissions.role) {
            roleSelect.value = payload.permissions.role;
            state.role = payload.permissions.role;
        }

        renderFileOptions(payload.files || [], payload.selectedFile);
        renderSheetOptions(payload.availableSheets || [], payload.selectedSheet);
        ensureDefaultPinnedColumns();
        renderPinControls();
        renderSummaryCards(payload.summary || {});
        renderTable();
        setPaginationUi();
        setCrudGuardrailsUi();
    };

    const savePendingEdits = async () => {
        const edits = [...state.pendingEdits.entries()]
            .map(([rowKey, entry]) => ({
                rowNumber: Number(rowKey),
                values: entry.values,
            }))
            .filter((item) => item.rowNumber && item.values && Object.keys(item.values).length);

        if (!edits.length) {
            updateBatchControls();
            return;
        }

        const { fileName, sheetName } = selectedFileAndSheet();
        const body = JSON.stringify({
            fileName,
            sheetName,
            role: state.role,
            edits,
        });

        state.isSavingBatch = true;
        updateBatchControls();

        try {
            const result = await requestWithRole('/api/master-plan/records/batch', {
                method: 'PUT',
                headers: { 'Content-Type': 'application/json' },
                body,
            });

            state.pendingEdits.clear();
            await loadRecords();
            window.liveDashboardController?.reload?.();
            showFeedback(`Batch save completed: ${result.updatedCells || 0} cell(s) across ${result.updatedRows || 0} row(s).`, 'success');
        } catch (error) {
            showFeedback(error.message, 'error');
        } finally {
            state.isSavingBatch = false;
            updateBatchControls();
        }
    };

    const discardPendingEdits = async () => {
        if (!state.pendingEdits.size) return;

        const confirmed = window.confirm('Discard all unsaved inline edits?');
        if (!confirmed) return;

        state.pendingEdits.clear();
        await loadRecords();
        showFeedback('Unsaved inline edits were discarded.', 'info');
    };

    const handleDeleteRecord = async (rowNumber) => {
        const { fileName, sheetName } = selectedFileAndSheet();
        const confirmation = window.confirm(`Delete row ${rowNumber} from ${fileName}? This cannot be undone.`);
        if (!confirmation) return;

        const query = new URLSearchParams({ fileName, sheetName });
        await requestWithRole(`/api/master-plan/records/${rowNumber}?${query.toString()}`, { method: 'DELETE' });
        await loadRecords();
        window.liveDashboardController?.reload?.();
        showFeedback(`Row ${rowNumber} deleted successfully.`, 'success');
    };

    const findRecordByRow = (rowNumber) => (state.payload?.records || []).find((item) => Number(item.rowNumber) === Number(rowNumber));

    const renderCellValue = (cellEl, value, { pending = false } = {}) => {
        const normalized = String(value ?? '');
        cellEl.setAttribute('data-value', normalized);
        if (!normalized) {
            cellEl.innerHTML = '<span class="text-slate-500">—</span>';
        } else {
            cellEl.innerHTML = `${escapeHtml(normalized)}${pending ? ' <span class="text-xs text-amber-300">• pending</span>' : ''}`;
        }

        cellEl.classList.toggle('ring-1', pending);
        cellEl.classList.toggle('ring-inset', pending);
        cellEl.classList.toggle('ring-amber-400/40', pending);
        cellEl.classList.toggle('bg-amber-500/10', pending);
    };

    const stageInlineChange = ({ rowNumber, key, oldValue, newValue, cellEl }) => {
        const record = findRecordByRow(rowNumber);
        if (!record) return;

        record.values[key] = newValue;
        stagePendingEdit({ rowNumber, key, oldValue, newValue });
        const pendingValue = getPendingCellValue(rowNumber, key);
        renderCellValue(cellEl, newValue, { pending: pendingValue !== undefined });
    };

    const startInlineEdit = (cellEl) => {
        if (cellEl.dataset.editable !== '1') {
            return;
        }

        if (cellEl.getAttribute('data-editing') === '1') {
            return;
        }

        const rowNumber = Number(cellEl.getAttribute('data-row'));
        const key = cellEl.getAttribute('data-key');
        if (!rowNumber || !key) {
            return;
        }

        const oldValue = cellEl.getAttribute('data-value') || '';
        const useTextarea = oldValue.length > 100 || /activity|remark|note|description|output/i.test(key);
        const input = document.createElement(useTextarea ? 'textarea' : 'input');

        if (!useTextarea) {
            input.type = 'text';
        } else {
            input.rows = 3;
        }

        input.value = oldValue;
        input.className = 'w-full rounded-lg border border-brand-500/50 bg-slate-950 px-2 py-1 text-sm text-slate-100 outline-none';
        cellEl.innerHTML = '';
        cellEl.appendChild(input);
        cellEl.setAttribute('data-editing', '1');
        input.focus();
        input.select();

        let finalized = false;
        const finish = async (commit) => {
            if (finalized) return;
            finalized = true;
            cellEl.removeAttribute('data-editing');

            const newValue = commit ? input.value.trim() : oldValue;
            if (newValue === oldValue) {
                renderCellValue(cellEl, oldValue);
                return;
            }

            stageInlineChange({ rowNumber, key, oldValue, newValue, cellEl });
        };

        input.addEventListener('keydown', async (event) => {
            if (event.key === 'Escape') {
                event.preventDefault();
                await finish(false);
                return;
            }

            if (!useTextarea && event.key === 'Enter') {
                event.preventDefault();
                await finish(true);
            }

            if (useTextarea && event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                event.preventDefault();
                await finish(true);
            }
        });

        input.addEventListener('blur', async () => {
            await finish(true);
        });
    };

    fileSelect.addEventListener('change', async () => {
        hideFeedback();
        try {
            await loadRecords({ resetPage: true });
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    sheetSelect.addEventListener('change', async () => {
        hideFeedback();
        try {
            await loadRecords({ resetPage: true });
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    roleSelect.addEventListener('change', async () => {
        state.role = roleSelect.value || 'editor';
        hideFeedback();
        try {
            await loadRecords();
            showFeedback(`Role switched to ${state.role}.`, 'info');
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    refreshButton.addEventListener('click', async () => {
        hideFeedback();
        try {
            await loadRecords();
            showFeedback('Master plan records refreshed.', 'success');
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    batchSaveButton.addEventListener('click', async () => {
        hideFeedback();
        await savePendingEdits();
    });

    discardButton.addEventListener('click', async () => {
        hideFeedback();
        try {
            await discardPendingEdits();
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    searchInput.addEventListener('input', () => {
        state.searchTerm = searchInput.value.trim();
        if (state.searchDebounceId) {
            clearTimeout(state.searchDebounceId);
        }

        state.searchDebounceId = setTimeout(async () => {
            try {
                await loadRecords({ resetPage: true });
            } catch (error) {
                showFeedback(error.message, 'error');
            }
        }, 250);
    });

    pinControls.addEventListener('click', (event) => {
        const button = event.target.closest('[data-pin-key]');
        if (!button) return;

        const key = button.getAttribute('data-pin-key');
        if (!key) return;

        if (state.pinKeys.has(key)) {
            state.pinKeys.delete(key);
        } else {
            state.pinKeys.add(key);
        }

        renderPinControls();
        applyPinnedColumns();
    });

    pageSizeSelect.addEventListener('change', async () => {
        state.pageSize = Number(pageSizeSelect.value || 25);
        try {
            await loadRecords({ resetPage: true });
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    prevPageButton.addEventListener('click', async () => {
        const pagination = state.payload?.pagination;
        if (!pagination?.hasPrevious) return;
        state.page -= 1;
        try {
            await loadRecords();
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    nextPageButton.addEventListener('click', async () => {
        const pagination = state.payload?.pagination;
        if (!pagination?.hasNext) return;
        state.page += 1;
        try {
            await loadRecords();
        } catch (error) {
            showFeedback(error.message, 'error');
        }
    });

    addButton.addEventListener('click', () => openModal('create'));

    tableBody.addEventListener('click', async (event) => {
        const target = event.target.closest('[data-mp-action]');
        if (!target) return;

        const action = target.getAttribute('data-mp-action');
        const rowNumber = Number(target.getAttribute('data-row'));
        if (!rowNumber) return;

        if (action === 'edit') {
            const record = (state.payload?.records || []).find((item) => Number(item.rowNumber) === rowNumber);
            if (record) {
                openModal('edit', record);
            }
            return;
        }

        if (action === 'delete') {
            hideFeedback();
            try {
                await handleDeleteRecord(rowNumber);
                clearPendingRow(rowNumber);
            } catch (error) {
                showFeedback(error.message, 'error');
            }
        }
    });

    tableBody.addEventListener('dblclick', (event) => {
        const cell = event.target.closest('.mp-inline-cell');
        if (!cell) return;
        startInlineEdit(cell);
    });

    modalForm.addEventListener('submit', async (event) => {
        event.preventDefault();
        hideFeedback();

        const values = collectFormValues();
        const { fileName, sheetName } = selectedFileAndSheet();
        const body = JSON.stringify({ fileName, sheetName, values, role: state.role });

        saveButton.disabled = true;
        saveButton.textContent = state.mode === 'edit' ? 'Updating…' : 'Saving…';

        try {
            if (state.mode === 'edit' && state.editingRow) {
                await requestWithRole(`/api/master-plan/records/${state.editingRow}`, {
                    method: 'PUT',
                    headers: { 'Content-Type': 'application/json' },
                    body,
                });
                clearPendingRow(state.editingRow);
                showFeedback(`Row ${state.editingRow} updated successfully.`, 'success');
            } else {
                await requestWithRole('/api/master-plan/records', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body,
                });
                showFeedback('Master plan activity created successfully.', 'success');
            }

            closeModal();
            await loadRecords({ resetPage: state.mode !== 'edit' });
            window.liveDashboardController?.reload?.();
        } catch (error) {
            showFeedback(error.message, 'error');
        } finally {
            saveButton.disabled = false;
            saveButton.textContent = state.mode === 'edit' ? 'Update Activity' : 'Save Activity';
        }
    });

    closeModalButton.addEventListener('click', closeModal);
    cancelModalButton.addEventListener('click', closeModal);

    modal.addEventListener('click', (event) => {
        if (event.target === modal) {
            closeModal();
        }
    });

    window.addEventListener('beforeunload', (event) => {
        if (!state.pendingEdits.size) return;
        event.preventDefault();
        event.returnValue = '';
    });

    window.addEventListener('resize', () => applyPinnedColumns());

    return {
        ensureLoaded,
    };
}

document.addEventListener('DOMContentLoaded', () => {
    setupNavigation();
    setupOverviewTabs();
    masterPlanController = setupMasterPlanCrud();
    setupTopLevelNavigation();
    const chartController = setupOverviewCharts();
    window.liveDashboardController = setupLiveDashboard(chartController);
    setupReportGenerator();
});