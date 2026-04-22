/* ============================================================
   Service Dashboard – app.js
   ============================================================ */

(function () {
  'use strict';

  /* ── Column Indices (0-based, Excel A=0) ─────────────────── */
  const COL = {
    partnerName:     8,   // I  - Partner / Team
    assignedUser:    9,   // J  - Assigned User
    projectName:     11,  // L  - Project Name
    category:        12,  // M  - Category (Hardware)
    projectId:       18,  // S  - Project ID
    lot:             20,  // U  - Lot
    province:        22,  // W  - Province
    serviceCenter:   23,  // X  - Service Center
    workType:        25,  // Z  - Work Type
    slaStart:        28,  // AC - SLA Start (date-time open)
    lastStageUpdate: 31   // AF - Last Stage Update (date-time close)
  };

  /* ── Chart Color Palette ─────────────────────────────────── */
  const PALETTE = [
    '#58a6ff','#3fb950','#f0883e','#bc8cff','#f85149',
    '#79c0ff','#56d364','#ffa657','#d2a8ff','#ff7b72',
    '#1f6feb','#238636','#e3b341','#8957e5','#da3633',
    '#388bfd','#2ea043','#fb8f44','#a371f7','#ff6a69'
  ];

  const CHART_DEFAULTS = {
    responsive: true,
    maintainAspectRatio: false,
    animation: { duration: 600, easing: 'easeOutQuart' },
    plugins: {
      legend: {
        labels: { color: '#8b949e', font: { family: 'Sarabun', size: 12 }, boxWidth: 12, padding: 12 }
      },
      tooltip: {
        backgroundColor: '#1c2333',
        borderColor: '#30363d',
        borderWidth: 1,
        titleColor: '#e6edf3',
        bodyColor: '#8b949e',
        titleFont: { family: 'Sarabun', size: 13 },
        bodyFont: { family: 'Sarabun', size: 12 },
        padding: 10,
        cornerRadius: 8
      }
    },
    scales: {
      x: {
        ticks: { color: '#8b949e', font: { family: 'Sarabun', size: 11 }, maxRotation: 45 },
        grid: { color: 'rgba(48,54,61,0.5)', drawBorder: false }
      },
      y: {
        ticks: { color: '#8b949e', font: { family: 'Sarabun', size: 11 } },
        grid: { color: 'rgba(48,54,61,0.5)', drawBorder: false },
        beginAtZero: true
      }
    }
  };

  /* ── State ───────────────────────────────────────────────── */
  let rawData      = [];
  let filteredData = [];
  let chartInstances = {};

  /* ══════════════════════════════════════════════════════════
     INIT
  ══════════════════════════════════════════════════════════ */
  $(function () {
    initDatePicker();
    initSelect2();
    bindEvents();
  });

  function initDatePicker() {
    flatpickr('#dateRange', {
      mode: 'range',
      dateFormat: 'd/m/Y',
      locale: 'th',
      allowInput: false,
      disableMobile: true
    });
  }

  function initSelect2() {
    ['#filterServiceCenter','#filterTeam','#filterProject','#filterAssignedUser','#filterLot']
      .forEach(function (sel) {
        $(sel).select2({
          placeholder: 'ทั้งหมด',
          allowClear: true,
          width: '100%',
          language: { noResults: function () { return 'ไม่พบข้อมูล'; } }
        });
      });
  }

  function bindEvents() {
    document.getElementById('fileInput').addEventListener('change', handleFile);
    document.getElementById('btnApplyFilter').addEventListener('click', applyFilters);
    document.getElementById('btnResetFilter').addEventListener('click', resetFilters);
  }

  /* ══════════════════════════════════════════════════════════
     FILE HANDLING & EXCEL PARSING
  ══════════════════════════════════════════════════════════ */
  function handleFile(e) {
    var file = e.target.files[0];
    e.target.value = '';
    if (!file) return;

    showLoading(true);

    var reader = new FileReader();
    reader.onload = function (evt) {
      try {
        var wb   = XLSX.read(new Uint8Array(evt.target.result), { type: 'array', cellDates: true });
        var ws   = wb.Sheets[wb.SheetNames[0]];
        var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });

        // Skip header row (row 0 assumed to be header)
        var dataRows = rows.slice(1).filter(function (r) {
          return r.some(function (c) { return c !== null && c !== ''; });
        });

        rawData = dataRows.map(mapRow).filter(Boolean);

        updateDataBadge(rawData.length);
        populateFilterOptions();
        resetFilterSelections();
        applyFilters();
      } catch (err) {
        console.error('Excel parse error:', err);
        alert('เกิดข้อผิดพลาดในการอ่านไฟล์:\n' + err.message);
      } finally {
        showLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function mapRow(row) {
    var slaStart = parseExcelDate(row[COL.slaStart]);
    if (!slaStart) return null; // require valid open date

    return {
      partnerName:     safeStr(row[COL.partnerName]),
      assignedUser:    safeStr(row[COL.assignedUser]),
      projectName:     safeStr(row[COL.projectName]),
      category:        safeStr(row[COL.category]),
      projectId:       safeStr(row[COL.projectId]),
      lot:             safeStr(row[COL.lot]),
      province:        safeStr(row[COL.province]),
      serviceCenter:   safeStr(row[COL.serviceCenter]),
      workType:        safeStr(row[COL.workType]),
      slaStart:        slaStart,
      closeDate:       parseExcelDate(row[COL.lastStageUpdate]),
      // Computed helpers
      dateKey:         toDateKey(slaStart),               // YYYY-MM-DD
      hour:            slaStart.getHours(),               // 0–23
      isClosed:        !!parseExcelDate(row[COL.lastStageUpdate]),
      resolutionHrs:   computeResolution(
                         slaStart,
                         parseExcelDate(row[COL.lastStageUpdate])
                       )
    };
  }

  /* ── Date helpers ───────────────────────────────────────── */
  function parseExcelDate(val) {
    if (val == null || val === '') return null;
    if (val instanceof Date) return isNaN(val.getTime()) ? null : val;

    var s = String(val).trim();
    if (!s) return null;

    // ISO / standard parse
    var d = new Date(s);
    if (!isNaN(d.getTime())) return d;

    // DD/MM/YYYY HH:MM or DD/MM/YYYY
    var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{2}))?/);
    if (m) {
      d = new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
      if (!isNaN(d.getTime())) return d;
    }
    return null;
  }

  function toDateKey(d) {
    var y = d.getFullYear();
    var m = pad2(d.getMonth() + 1);
    var day = pad2(d.getDate());
    return y + '-' + m + '-' + day;
  }

  function computeResolution(start, end) {
    if (!start || !end) return null;
    var hrs = (end - start) / 3600000;
    return hrs > 0 ? hrs : null;
  }

  function pad2(n) { return n < 10 ? '0' + n : '' + n; }
  function safeStr(v) { return v == null ? '' : String(v).trim(); }

  /* ══════════════════════════════════════════════════════════
     FILTERS
  ══════════════════════════════════════════════════════════ */
  function populateFilterOptions() {
    fillSelect('#filterServiceCenter', unique('partnerName'));
    fillSelect('#filterTeam',          unique('serviceCenter'));
    fillSelect('#filterProject',       unique('projectName'));
    fillSelect('#filterAssignedUser',  unique('assignedUser'));
    fillSelect('#filterLot',           unique('lot'));
  }

  function unique(key) {
    var seen = {};
    var result = [];
    rawData.forEach(function (d) {
      var v = d[key];
      if (v && !seen[v]) { seen[v] = 1; result.push(v); }
    });
    return result.sort();
  }

  function fillSelect(sel, options) {
    var $el = $(sel);
    $el.empty();
    options.forEach(function (o) { $el.append(new Option(o, o)); });
    $el.trigger('change');
  }

  function resetFilterSelections() {
    var fp = document.getElementById('dateRange')._flatpickr;
    if (fp) fp.clear();
    ['#filterServiceCenter','#filterTeam','#filterProject','#filterAssignedUser','#filterLot']
      .forEach(function (s) { $(s).val(null).trigger('change'); });
  }

  function resetFilters() {
    resetFilterSelections();
    if (rawData.length) applyFilters();
  }

  function readFilters() {
    var fp    = document.getElementById('dateRange')._flatpickr;
    var dates = fp ? fp.selectedDates : [];
    return {
      dateFrom:      dates[0] || null,
      dateTo:        dates[1] || dates[0] || null,
      partnerFilter:  valOrEmpty('#filterServiceCenter'),
      team:          valOrEmpty('#filterTeam'),
      project:       valOrEmpty('#filterProject'),
      assignedUser:  valOrEmpty('#filterAssignedUser'),
      lot:           valOrEmpty('#filterLot')
    };
  }

  function valOrEmpty(sel) {
    return $(sel).val() || [];
  }

  function applyFilters() {
    var f = readFilters();

    filteredData = rawData.filter(function (row) {
      if (f.dateFrom && row.slaStart < f.dateFrom) return false;
      if (f.dateTo) {
        var end = new Date(f.dateTo);
        end.setHours(23, 59, 59, 999);
        if (row.slaStart > end) return false;
      }
      if (f.partnerFilter.length && !f.partnerFilter.includes(row.partnerName))   return false;
      if (f.team.length          && !f.team.includes(row.serviceCenter))          return false;
      if (f.project.length       && !f.project.includes(row.projectName))         return false;
      if (f.assignedUser.length  && !f.assignedUser.includes(row.assignedUser))   return false;
      if (f.lot.length           && !f.lot.includes(row.lot))                     return false;
      return true;
    });

    renderDashboard();
  }

  /* ══════════════════════════════════════════════════════════
     DASHBOARD RENDERING
  ══════════════════════════════════════════════════════════ */
  function renderDashboard() {
    document.getElementById('emptyState').style.display = 'none';
    document.getElementById('dashboardContent').style.display = 'block';

    renderKPIs();
    renderDailyTrend();
    renderHourlyTrend();
    renderLotChart();
    renderServiceCenterChart();
    renderHardwareCategoryChart();
    renderProvinceChart();
  }

  /* ── KPIs ───────────────────────────────────────────────── */
  function renderKPIs() {
    var total    = filteredData.length;
    var closed   = filteredData.filter(function (d) { return d.isClosed; }).length;
    var resTimes = filteredData.map(function (d) { return d.resolutionHrs; }).filter(Boolean);
    var avgHrs   = resTimes.length
                   ? (resTimes.reduce(function (a, b) { return a + b; }, 0) / resTimes.length).toFixed(1)
                   : '-';
    var projects = new Set(filteredData.map(function (d) { return d.projectId; })).size;
    var provs    = new Set(filteredData.map(function (d) { return d.province; })).size;

    animateCounter('kpiTotal',     total);
    animateCounter('kpiClosed',    closed);
    document.getElementById('kpiAvgHours').textContent = avgHrs;
    animateCounter('kpiProjects',  projects);
    animateCounter('kpiProvinces', provs);
  }

  function animateCounter(id, target) {
    var el  = document.getElementById(id);
    var cur = 0;
    var step = Math.max(1, Math.ceil(target / 40));
    clearInterval(el._timer);
    el._timer = setInterval(function () {
      cur = Math.min(cur + step, target);
      el.textContent = cur.toLocaleString('th-TH');
      if (cur >= target) clearInterval(el._timer);
    }, 25);
  }

  /* ── Chart Helpers ───────────────────────────────────────── */
  function destroyChart(key) {
    if (chartInstances[key]) {
      chartInstances[key].destroy();
      delete chartInstances[key];
    }
  }

  function countBy(key) {
    var map = {};
    filteredData.forEach(function (d) {
      var v = d[key];
      if (v) map[v] = (map[v] || 0) + 1;
    });
    return map;
  }

  function sortedEntries(map, desc) {
    var entries = Object.entries(map);
    return desc
      ? entries.sort(function (a, b) { return b[1] - a[1]; })
      : entries.sort(function (a, b) { return a[0].localeCompare(b[0]); });
  }

  function colorArray(n, alpha) {
    alpha = alpha || 'CC';
    return Array.from({ length: n }, function (_, i) {
      return PALETTE[i % PALETTE.length] + alpha;
    });
  }

  /* ── 1. Daily Trend ─────────────────────────────────────── */
  function renderDailyTrend() {
    destroyChart('daily');

    var countMap = countBy('dateKey');
    var sorted   = Object.keys(countMap).sort();
    var values   = sorted.map(function (k) { return countMap[k]; });

    // 7-day moving average
    var ma7 = values.map(function (_, i) {
      var slice = values.slice(Math.max(0, i - 6), i + 1);
      return (slice.reduce(function (a, b) { return a + b; }, 0) / slice.length).toFixed(1);
    });

    var labels = sorted.map(shortDate);
    var showDots = sorted.length <= 60;

    var badge = document.getElementById('badgeDaily');
    if (badge) badge.textContent = sorted.length + ' วัน';

    var ctx = document.getElementById('dailyTrendChart').getContext('2d');
    var grad = ctx.createLinearGradient(0, 0, 0, 260);
    grad.addColorStop(0, 'rgba(88,166,255,0.35)');
    grad.addColorStop(1, 'rgba(88,166,255,0.01)');

    chartInstances['daily'] = new Chart(ctx, {
      type: 'line',
      data: {
        labels: labels,
        datasets: [
          {
            label: 'จำนวน Ticket',
            data: values,
            borderColor: '#58a6ff',
            backgroundColor: grad,
            fill: true,
            tension: 0.35,
            pointRadius: showDots ? 3 : 0,
            pointHoverRadius: 5,
            borderWidth: 2
          },
          {
            label: 'ค่าเฉลี่ย 7 วัน',
            data: ma7,
            borderColor: '#f0883e',
            backgroundColor: 'transparent',
            fill: false,
            borderDash: [6, 4],
            tension: 0.35,
            pointRadius: 0,
            borderWidth: 1.5
          }
        ]
      },
      options: Object.assign({}, CHART_DEFAULTS, {
        interaction: { mode: 'index', intersect: false }
      })
    });
  }

  /* ── 2. Hourly Trend ─────────────────────────────────────── */
  function renderHourlyTrend() {
    destroyChart('hourly');

    var counts = new Array(24).fill(0);
    filteredData.forEach(function (d) { counts[d.hour]++; });

    var total  = filteredData.length;
    var avg    = total / 24;
    var labels = Array.from({ length: 24 }, function (_, i) { return pad2(i) + ':00'; });
    var colors = counts.map(function (v) {
      return v >= avg ? 'rgba(88,166,255,0.8)' : 'rgba(88,166,255,0.35)';
    });

    // Find peak hour
    var peakHour = counts.indexOf(Math.max.apply(null, counts));

    var ctx = document.getElementById('hourlyTrendChart').getContext('2d');
    chartInstances['hourly'] = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: labels,
        datasets: [
          {
            label: 'จำนวน Ticket',
            data: counts,
            backgroundColor: colors,
            borderColor: '#58a6ff',
            borderWidth: 1,
            borderRadius: 4
          },
          {
            label: 'เฉลี่ยต่อชั่วโมง',
            data: new Array(24).fill(parseFloat(avg.toFixed(1))),
            type: 'line',
            borderColor: '#f0883e',
            backgroundColor: 'transparent',
            borderDash: [6, 4],
            pointRadius: 0,
            borderWidth: 1.5,
            tension: 0
          }
        ]
      },
      options: Object.assign({}, CHART_DEFAULTS, {
        plugins: Object.assign({}, CHART_DEFAULTS.plugins, {
          tooltip: Object.assign({}, CHART_DEFAULTS.plugins.tooltip, {
            callbacks: {
              afterTitle: function (items) {
                if (items[0] && items[0].dataIndex === peakHour) {
                  return '★ ชั่วโมงที่ Ticket เกิดมากที่สุด';
                }
              }
            }
          })
        })
      })
    });
  }

  /* ── 3. Lot Chart ────────────────────────────────────────── */
  function renderLotChart() {
    destroyChart('lot');

    var entries = sortedEntries(countBy('lot'), true);
    if (!entries.length) { showEmpty('lotChart'); return; }

    var labels = entries.map(function (e) { return e[0]; });
    var values = entries.map(function (e) { return e[1]; });
    var bgs    = colorArray(labels.length, 'CC');
    var bds    = colorArray(labels.length, 'FF');

    var ctx = document.getElementById('lotChart').getContext('2d');
    chartInstances['lot'] = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: labels,
        datasets: [{ label: 'จำนวน Ticket', data: values, backgroundColor: bgs, borderColor: bds, borderWidth: 1, borderRadius: 4 }]
      },
      options: Object.assign({}, CHART_DEFAULTS, {
        indexAxis: 'y',
        plugins: Object.assign({}, CHART_DEFAULTS.plugins, { legend: { display: false } }),
        scales: {
          x: CHART_DEFAULTS.scales.x,
          y: Object.assign({}, CHART_DEFAULTS.scales.y, {
            ticks: { color: '#8b949e', font: { family: 'Sarabun', size: 11 }, maxRotation: 0 }
          })
        }
      })
    });
  }

  /* ── 4. Service Center Chart ────────────────────────────── */
  function renderServiceCenterChart() {
    destroyChart('sc');

    var entries = sortedEntries(countBy('serviceCenter'), true);
    if (!entries.length) { showEmpty('serviceCenterChart'); return; }

    var labels = entries.map(function (e) { return e[0]; });
    var values = entries.map(function (e) { return e[1]; });

    var ctx = document.getElementById('serviceCenterChart').getContext('2d');

    if (labels.length <= 10) {
      // Doughnut for small number of categories
      chartInstances['sc'] = new Chart(ctx, {
        type: 'doughnut',
        data: {
          labels: labels,
          datasets: [{
            data: values,
            backgroundColor: colorArray(labels.length, 'CC'),
            borderColor: colorArray(labels.length, 'FF'),
            borderWidth: 2,
            hoverOffset: 10
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: { duration: 600 },
          plugins: Object.assign({}, CHART_DEFAULTS.plugins, {
            legend: {
              position: 'right',
              labels: { color: '#8b949e', font: { family: 'Sarabun', size: 11 }, boxWidth: 12, padding: 8 }
            }
          }),
          cutout: '55%'
        }
      });
    } else {
      // Horizontal bar for many categories
      chartInstances['sc'] = new Chart(ctx, {
        type: 'bar',
        data: {
          labels: labels,
          datasets: [{ label: 'จำนวน Ticket', data: values, backgroundColor: colorArray(labels.length, 'CC'), borderColor: colorArray(labels.length, 'FF'), borderWidth: 1, borderRadius: 4 }]
        },
        options: Object.assign({}, CHART_DEFAULTS, {
          indexAxis: 'y',
          plugins: Object.assign({}, CHART_DEFAULTS.plugins, { legend: { display: false } })
        })
      });
    }
  }

  /* ── 5. Hardware Category Top 10 ────────────────────────── */
  function renderHardwareCategoryChart() {
    destroyChart('hw');

    var entries = sortedEntries(countBy('category'), true).slice(0, 10);
    if (!entries.length) { showEmpty('hardwareCategoryChart'); return; }

    var labels = entries.map(function (e) { return e[0]; });
    var values = entries.map(function (e) { return e[1]; });

    var ctx = document.getElementById('hardwareCategoryChart').getContext('2d');
    chartInstances['hw'] = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: labels,
        datasets: [{
          label: 'จำนวน Ticket',
          data: values,
          backgroundColor: 'rgba(188,140,255,0.55)',
          borderColor: '#bc8cff',
          borderWidth: 1,
          borderRadius: 4
        }]
      },
      options: Object.assign({}, CHART_DEFAULTS, {
        indexAxis: 'y',
        plugins: Object.assign({}, CHART_DEFAULTS.plugins, { legend: { display: false } }),
        scales: {
          x: CHART_DEFAULTS.scales.x,
          y: Object.assign({}, CHART_DEFAULTS.scales.y, {
            ticks: { color: '#8b949e', font: { family: 'Sarabun', size: 11 }, maxRotation: 0 }
          })
        }
      })
    });
  }

  /* ── 6. Province Top 10 ──────────────────────────────────── */
  function renderProvinceChart() {
    destroyChart('prov');

    var entries = sortedEntries(countBy('province'), true).slice(0, 10);
    if (!entries.length) { showEmpty('provinceChart'); return; }

    var labels = entries.map(function (e) { return e[0]; });
    var values = entries.map(function (e) { return e[1]; });
    var bgs    = colorArray(labels.length, 'BB');
    var bds    = colorArray(labels.length, 'FF');

    var ctx = document.getElementById('provinceChart').getContext('2d');
    chartInstances['prov'] = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: labels,
        datasets: [{
          label: 'จำนวน Ticket',
          data: values,
          backgroundColor: bgs,
          borderColor: bds,
          borderWidth: 1,
          borderRadius: 5
        }]
      },
      options: Object.assign({}, CHART_DEFAULTS, {
        plugins: Object.assign({}, CHART_DEFAULTS.plugins, { legend: { display: false } })
      })
    });
  }

  /* ── Empty chart placeholder ─────────────────────────────── */
  function showEmpty(canvasId) {
    var canvas = document.getElementById(canvasId);
    if (!canvas) return;
    var ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.font = "14px 'Sarabun', sans-serif";
    ctx.fillStyle = '#6e7681';
    ctx.textAlign = 'center';
    ctx.fillText('ไม่มีข้อมูลในช่วงที่เลือก', canvas.width / 2, canvas.height / 2);
  }

  /* ══════════════════════════════════════════════════════════
     UI UTILITIES
  ══════════════════════════════════════════════════════════ */
  function showLoading(show) {
    document.getElementById('loadingOverlay').style.display = show ? 'flex' : 'none';
  }

  function updateDataBadge(count) {
    var el = document.getElementById('dataStatus');
    el.innerHTML = '<i class="bi bi-database-check me-1"></i>โหลดแล้ว ' + count.toLocaleString('th-TH') + ' รายการ';
    el.classList.add('loaded');
  }

  function shortDate(dateKey) {
    // dateKey = YYYY-MM-DD → DD/MM
    var parts = dateKey.split('-');
    return parts[2] + '/' + parts[1];
  }

}());
