import React, { useState, useEffect, useCallback, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import { createClient } from '@supabase/supabase-js';
import {
  Search,
  Filter,
  TrendingUp,
  AlertTriangle,
  CheckCircle,
  RefreshCw,
  BarChart2,
  ShieldAlert,
  FileText,
  Sun,
  Moon,
  ChevronLeft,
  ChevronRight,
  Coins,
  AlertCircle,
  Download,
  User,
  Lock,
  UserX,
  Plus,
  Trash2,
  Edit,
  LogOut,
  Key,
  Eye,
  EyeOff,
  Wrench,
  ChevronDown,
  FileSpreadsheet,
  FileDown
} from 'lucide-react';

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL || 'https://zhrztgxvpteituddnuqu.supabase.co';
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY || 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Inpocnp0Z3h2cHRlaXR1ZGRudXF1Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODIyMDAzNDksImV4cCI6MjA5Nzc3NjM0OX0.RZM7IQpgr3vjI4wnmPNsph-0wI6GJb9-iLngwBlU4XI';
const supabase = createClient(supabaseUrl, supabaseAnonKey);

// =========================================================================
// MAINTENANCE MODE TOGGLE FOR VERTICAL REVENUE
// Change this to `false` (or remove) whenever you want to restore the normal view.
// =========================================================================
const IS_VERTICAL_REVENUE_UNDER_MAINTENANCE = false;

// Lightweight, high-performance CSV parser
function parseCSV(text) {
  const lines = [];
  let row = [""];
  let inQuotes = false;
  const len = text.length;
  for (let i = 0; i < len; i++) {
    const char = text[i];
    if (char === '"') {
      if (inQuotes && text[i + 1] === '"') {
        row[row.length - 1] += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      row.push("");
    } else if ((char === '\r' || char === '\n') && !inQuotes) {
      if (char === '\r' && text[i + 1] === '\n') {
        i++;
      }
      lines.push(row);
      row = [""];
    } else {
      row[row.length - 1] += char;
    }
  }
  if (row.length > 1 || row[0] !== "") {
    lines.push(row);
  }
  return lines;
}

function csvToObjects(text) {
  const lines = parseCSV(text);
  if (lines.length === 0) return [];
  const headers = lines[0].map(h => h.trim());
  const result = [];
  const len = lines.length;
  for (let i = 1; i < len; i++) {
    const row = lines[i];
    if (row.length !== headers.length) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j].trim();
    }
    result.push(obj);
  }
  return result;
}

// Utility to clean and parse number values
const parseNumber = (val) => {
  if (!val || val === '-' || val === '–' || val === '') return 0;
  const cleaned = String(val).replace(/,/g, '').replace(/%/g, '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
};

// Formats Indian currency (INR)
const formatINR = (value) => {
  if (value === undefined || value === null || isNaN(value)) return '₹0.00';
  return new Intl.NumberFormat('en-IN', {
    style: 'currency',
    currency: 'INR',
    maximumFractionDigits: 2
  }).format(value);
};

// Formats table cells (returns – for 0)
const formatTableValue = (value) => {
  if (value === undefined || value === null || isNaN(value) || value === 0) return '–';
  return new Intl.NumberFormat('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(value);
};

// Formats YYYY-MM-DD report date to DD-MMM-YYYY
const formatReportDate = (dateStr) => {
  if (!dateStr) return '–';
  const parts = dateStr.split('-');
  if (parts.length === 3 && parts[0].length === 4) {
    const year = parts[0];
    const month = parts[1];
    const day = parts[2];
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const mIdx = parseInt(month, 10) - 1;
    if (mIdx >= 0 && mIdx < 12) {
      return `${day}-${months[mIdx]}-${year}`;
    }
  }
  return dateStr;
};

// Sorts months chronologically (supports "May 2026" and "May-26")
const getSortedUniqueMonths = (data) => {
  const months = Array.from(new Set(data.map(d => d.Month).filter(Boolean)));
  const monthOrder = {
    'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
    'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12
  };
  return months.sort((a, b) => {
    const parse = (s) => {
      const parts = String(s).trim().split(/[\s-]+/);
      if (parts.length < 2) return 0;
      const m = parts[0].substring(0, 3);
      let y = parseInt(parts[1], 10);
      if (y < 100) y += 2000;
      return y * 12 + (monthOrder[m] || 0);
    };
    return parse(a) - parse(b);
  });
};

// Column header dropdown filter component
function ColumnHeaderFilter({ title, columnName, allValues, selectedFilters, onChange }) {
  const [isOpen, setIsOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');

  // Get unique sorted values for this column
  const uniqueValues = useMemo(() => {
    const vals = Array.from(new Set(allValues.map(v => (v === undefined || v === null) ? '' : String(v).trim()).filter(x => x !== '')));
    return vals.sort((a, b) => {
      const numA = parseFloat(a.replace(/,/g, ''));
      const numB = parseFloat(b.replace(/,/g, ''));
      if (!isNaN(numA) && !isNaN(numB)) {
        return numA - numB;
      }
      return a.localeCompare(b);
    });
  }, [allValues]);

  // Filter values inside dropdown based on search
  const filteredVals = useMemo(() => {
    if (!searchTerm.trim()) return uniqueValues;
    const s = searchTerm.toLowerCase();
    return uniqueValues.filter(v => v.toLowerCase().includes(s));
  }, [uniqueValues, searchTerm]);

  const handleCheckboxChange = (val, checked) => {
    const next = new Set(selectedFilters || []);
    if (checked) {
      next.add(val);
    } else {
      next.delete(val);
    }
    onChange(columnName, next);
  };

  const handleSelectAll = () => {
    onChange(columnName, new Set(uniqueValues));
  };

  const handleClear = () => {
    onChange(columnName, new Set());
  };

  const toggle = (e) => {
    e.stopPropagation();
    setIsOpen(!isOpen);
  };

  useEffect(() => {
    if (!isOpen) return;
    const handleOutsideClick = () => setIsOpen(false);
    document.addEventListener('click', handleOutsideClick);
    return () => document.removeEventListener('click', handleOutsideClick);
  }, [isOpen]);

  const activeCount = selectedFilters ? selectedFilters.size : 0;
  const isFiltered = activeCount > 0 && activeCount < uniqueValues.length;

  return (
    <div className="header-filter-container" style={{ position: 'relative', display: 'inline-flex', alignItems: 'center', gap: '6px' }}>
      <span className="th-title" style={{ whiteSpace: 'nowrap' }}>{title}</span>
      <button
        type="button"
        onClick={toggle}
        className={`filter-toggle-btn ${isFiltered ? 'active' : ''}`}
        style={{
          background: 'none',
          border: 'none',
          color: isFiltered ? 'var(--color-primary)' : 'var(--text-muted)',
          cursor: 'pointer',
          padding: '2px',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center'
        }}
      >
        <Filter size={12} />
      </button>

      {isOpen && (
        <div
          className="header-filter-popup"
          onClick={(e) => e.stopPropagation()}
          style={{
            position: 'absolute',
            top: '100%',
            left: 0,
            backgroundColor: 'var(--bg-input)',
            border: '1px solid var(--border-color)',
            borderRadius: 'var(--radius-sm)',
            padding: '10px',
            boxShadow: 'var(--shadow-premium)',
            zIndex: 1000,
            minWidth: '220px',
            maxHeight: '320px',
            display: 'flex',
            flexDirection: 'column',
            gap: '8px'
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <span style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Filter {title}</span>
            <div style={{ display: 'flex', gap: '8px' }}>
              <button type="button" onClick={handleSelectAll} className="filter-popup-btn">All</button>
              <button type="button" onClick={handleClear} className="filter-popup-btn">Clear</button>
            </div>
          </div>

          <input
            type="text"
            placeholder="Search..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            style={{
              width: '100%',
              padding: '4px 8px',
              fontSize: '0.8rem',
              borderRadius: '4px',
              border: '1px solid var(--border-color)',
              backgroundColor: 'var(--bg-app)',
              color: 'var(--text-primary)'
            }}
          />

          <div
            style={{
              overflowY: 'auto',
              maxHeight: '180px',
              display: 'flex',
              flexDirection: 'column',
              gap: '6px',
              paddingRight: '4px',
              textAlign: 'left',
              paddingBottom: '100px' // Spacing of approx 5 rows at bottom for easy scrolling/viewing options
            }}
          >
            {filteredVals.length === 0 ? (
              <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>No matches</span>
            ) : (
              filteredVals.map(val => {
                const isChecked = selectedFilters ? selectedFilters.has(val) : false;
                const displayVal = columnName === 'Category' ? translateCategoryVal(val) : val;
                return (
                  <label key={val} style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '0.8rem', color: 'var(--text-primary)' }}>
                    <input
                      type="checkbox"
                      checked={isChecked}
                      onChange={(e) => handleCheckboxChange(val, e.target.checked)}
                      style={{ cursor: 'pointer' }}
                    />
                    <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={displayVal}>{displayVal}</span>
                  </label>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
}

// Category translation utility
const translateCategoryVal = (val) => {
  const categoryDisplayNames = {
    'CCS': 'CCS',
    'FS': 'FS',
    'IRGB': 'IRGB',
    'MO': 'MO',
    'Parcel': 'Parcel',
    'PLI': 'PLI(4% of total)',
    'PLI Direct Cost': 'PLI-Direct Cost',
    'RPLI': 'RPLI(12% of total)',
    'RPLI Direct Cost': 'RPLI-Direct Cost'
  };
  return categoryDisplayNames[val] || val;
};

// Top Scrollbar component for dual horizontal scrolling without CSS transforms
function TopScrollbar({ targetRef }) {
  const scrollRef = useRef(null);
  const [contentWidth, setContentWidth] = useState(0);

  useEffect(() => {
    if (!targetRef.current) return;
    const updateWidth = () => {
      if (targetRef.current) {
        setContentWidth(targetRef.current.scrollWidth);
      }
    };
    updateWidth();
    const observer = new ResizeObserver(updateWidth);
    observer.observe(targetRef.current);
    return () => observer.disconnect();
  }, [targetRef]);

  const onScroll = () => {
    if (scrollRef.current && targetRef.current) {
      if (Math.abs(targetRef.current.scrollLeft - scrollRef.current.scrollLeft) > 1) {
        targetRef.current.scrollLeft = scrollRef.current.scrollLeft;
      }
    }
  };

  useEffect(() => {
    const target = targetRef.current;
    if (!target) return;
    const handleTargetScroll = () => {
      if (scrollRef.current) {
        if (Math.abs(scrollRef.current.scrollLeft - target.scrollLeft) > 1) {
          scrollRef.current.scrollLeft = target.scrollLeft;
        }
      }
    };
    target.addEventListener('scroll', handleTargetScroll, { passive: true });
    return () => target.removeEventListener('scroll', handleTargetScroll);
  }, [targetRef]);

  if (!contentWidth) return null;

  return (
    <div
      ref={scrollRef}
      onScroll={onScroll}
      className="custom-top-scrollbar"
      style={{
        overflowX: 'auto',
        overflowY: 'hidden',
        height: '10px',
        width: '100%',
        marginBottom: '4px',
        backgroundColor: 'rgba(201, 162, 39, 0.05)',
        borderRadius: '3px'
      }}
    >
      <div style={{ width: `${contentWidth}px`, height: '1px' }} />
    </div>
  );
}

// SVG-based responsive Chart Components
function SVGPieChart({ data, colors }) {
  const total = data.reduce((sum, item) => sum + (item.value || 0), 0);
  if (total === 0) return <div style={{ color: 'var(--text-muted)', padding: '20px', fontSize: '0.85rem' }}>No data to display</div>;

  let accumulatedAngle = 0;
  const radius = 80;
  const cx = 90;
  const cy = 90;

  return (
    <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', alignItems: 'center', justifyContent: 'center', padding: '10px' }}>
      <svg width="180" height="180" viewBox="0 0 180 180">
        {data.map((item, idx) => {
          if (!item.value || item.value <= 0) return null;
          const percentage = item.value / total;
          const angle = percentage * 360;

          const x1 = cx + radius * Math.cos((accumulatedAngle - 90) * Math.PI / 180);
          const y1 = cy + radius * Math.sin((accumulatedAngle - 90) * Math.PI / 180);

          accumulatedAngle += angle;

          const x2 = cx + radius * Math.cos((accumulatedAngle - 90) * Math.PI / 180);
          const y2 = cy + radius * Math.sin((accumulatedAngle - 90) * Math.PI / 180);

          const largeArcFlag = angle > 180 ? 1 : 0;
          const pathData = `
            M ${cx} ${cy}
            L ${x1} ${y1}
            A ${radius} ${radius} 0 ${largeArcFlag} 1 ${x2} ${y2}
            Z
          `;

          const color = colors[idx % colors.length];
          return (
            <path
              key={idx}
              d={pathData}
              fill={color}
              stroke="var(--bg-card)"
              strokeWidth="1.5"
              style={{ transition: 'opacity 0.2s', cursor: 'pointer' }}
            >
              <title>{item.label}: {new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR', maximumFractionDigits: 0 }).format(item.value)} ({(percentage * 100).toFixed(1)}%)</title>
            </path>
          );
        })}
      </svg>
      <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', alignSelf: 'center', textAlign: 'left', maxWidth: '280px', fontSize: '0.8rem' }}>
        {data.map((item, idx) => {
          if (!item.value || item.value <= 0) return null;
          const color = colors[idx % colors.length];
          return (
            <div key={idx} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span style={{ display: 'inline-block', width: '10px', height: '10px', backgroundColor: color, borderRadius: '2px', flexShrink: 0 }}></span>
              <span style={{ color: 'var(--text-primary)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={item.label}>
                {item.label}: <strong>{new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR', maximumFractionDigits: 0 }).format(item.value)}</strong> ({(item.value / total * 100).toFixed(1)}%)
              </span>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function SVGBarChart({ data, colors }) {
  const maxVal = Math.max(...data.map(item => Math.max(item.value || 0, item.value2 || 0)), 1);
  const chartHeight = 220;
  const chartWidth = 550;
  const paddingLeft = 60;
  const paddingRight = 20;
  const paddingTop = 20;
  const paddingBottom = 40;
  const graphHeight = chartHeight - paddingTop - paddingBottom;
  const graphWidth = chartWidth - paddingLeft - paddingRight;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', width: '100%', padding: '10px' }}>
      <svg width="100%" height={chartHeight} viewBox={`0 0 ${chartWidth} ${chartHeight}`} style={{ maxWidth: '650px' }}>
        {/* Y Axis Gridlines and Labels */}
        {[0, 0.25, 0.5, 0.75, 1].map((ratio, idx) => {
          const y = paddingTop + graphHeight * (1 - ratio);
          const gridVal = new Intl.NumberFormat('en-IN', { notation: 'compact', compactDisplay: 'short' }).format(maxVal * ratio);
          return (
            <g key={idx}>
              <line x1={paddingLeft} y1={y} x2={chartWidth - paddingRight} y2={y} stroke="rgba(255,255,255,0.06)" strokeDasharray="3" />
              <text x={paddingLeft - 10} y={y + 3} fill="var(--text-muted)" fontSize="9" textAnchor="end">{gridVal}</text>
            </g>
          );
        })}

        {/* Bars */}
        {data.map((item, idx) => {
          const x = paddingLeft + (graphWidth / data.length) * idx;
          const barWidth = (graphWidth / data.length) * 0.65;
          const barSpacing = (graphWidth / data.length) * 0.175;

          const bar1Height = ((item.value || 0) / maxVal) * graphHeight;
          const bar1Y = paddingTop + graphHeight - bar1Height;
          const color1 = colors[0 % colors.length];

          const hasTwoBars = item.value2 !== undefined;
          const singleBarWidth = hasTwoBars ? barWidth / 2 - 2 : barWidth;

          return (
            <g key={idx}>
              {/* Bar 1 */}
              <rect
                x={x + barSpacing}
                y={bar1Y}
                width={singleBarWidth}
                height={bar1Height}
                fill={color1}
                rx="3"
                style={{ transition: 'all 0.3s', cursor: 'pointer' }}
              >
                <title>{item.label}: {new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR' }).format(item.value)}</title>
              </rect>

              {/* Bar 2 */}
              {hasTwoBars && (
                <rect
                  x={x + barSpacing + singleBarWidth + 4}
                  y={paddingTop + graphHeight - ((item.value2 || 0) / maxVal) * graphHeight}
                  width={singleBarWidth}
                  height={((item.value2 || 0) / maxVal) * graphHeight}
                  fill={colors[1 % colors.length]}
                  rx="3"
                  style={{ transition: 'all 0.3s', cursor: 'pointer' }}
                >
                  <title>{item.label} (Allotted/P2): {new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR' }).format(item.value2)}</title>
                </rect>
              )}

              {/* Label */}
              <text
                x={x + barSpacing + barWidth / 2}
                y={chartHeight - paddingBottom + 16}
                fill="var(--text-secondary)"
                fontSize="9"
                textAnchor="middle"
              >
                {item.label.length > 10 ? item.label.substring(0, 9) + '..' : item.label}
              </text>
            </g>
          );
        })}
        {/* X Axis line */}
        <line x1={paddingLeft} y1={chartHeight - paddingBottom} x2={chartWidth - paddingRight} y2={chartHeight - paddingBottom} stroke="var(--border-color)" />
      </svg>
    </div>
  );
}

function SVGLineChart({ data, colors }) {
  const maxVal = Math.max(...data.map(item => Math.max(item.value || 0, item.value2 || 0)), 1);
  const chartHeight = 220;
  const chartWidth = 550;
  const paddingLeft = 60;
  const paddingRight = 20;
  const paddingTop = 20;
  const paddingBottom = 40;
  const graphHeight = chartHeight - paddingTop - paddingBottom;
  const graphWidth = chartWidth - paddingLeft - paddingRight;

  const points1 = data.map((item, idx) => {
    const x = paddingLeft + (graphWidth / (data.length - 1 || 1)) * idx;
    const y = paddingTop + graphHeight - ((item.value || 0) / maxVal) * graphHeight;
    return `${x},${y}`;
  }).join(' ');

  const pathD1 = points1 ? `M ${points1}` : '';

  const hasLine2 = data.some(item => item.value2 !== undefined);
  const points2 = hasLine2 ? data.map((item, idx) => {
    const x = paddingLeft + (graphWidth / (data.length - 1 || 1)) * idx;
    const y = paddingTop + graphHeight - ((item.value2 || 0) / maxVal) * graphHeight;
    return `${x},${y}`;
  }).join(' ') : '';
  const pathD2 = points2 ? `M ${points2}` : '';

  return (
    <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', width: '100%', padding: '10px' }}>
      <svg width="100%" height={chartHeight} viewBox={`0 0 ${chartWidth} ${chartHeight}`} style={{ maxWidth: '650px' }}>
        {/* Y Gridlines and Labels */}
        {[0, 0.25, 0.5, 0.75, 1].map((ratio, idx) => {
          const y = paddingTop + graphHeight * (1 - ratio);
          const gridVal = new Intl.NumberFormat('en-IN', { notation: 'compact', compactDisplay: 'short' }).format(maxVal * ratio);
          return (
            <g key={idx}>
              <line x1={paddingLeft} y1={y} x2={chartWidth - paddingRight} y2={y} stroke="rgba(255,255,255,0.06)" strokeDasharray="3" />
              <text x={paddingLeft - 10} y={y + 3} fill="var(--text-muted)" fontSize="9" textAnchor="end">{gridVal}</text>
            </g>
          );
        })}

        {/* Path Line 1 */}
        {pathD1 && (
          <path
            d={pathD1}
            fill="none"
            stroke={colors[0 % colors.length]}
            strokeWidth="3"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        )}

        {/* Path Line 2 */}
        {hasLine2 && pathD2 && (
          <path
            d={pathD2}
            fill="none"
            stroke={colors[1 % colors.length]}
            strokeWidth="3"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        )}

        {/* Dots & Labels */}
        {data.map((item, idx) => {
          const x = paddingLeft + (graphWidth / (data.length - 1 || 1)) * idx;
          const y1 = paddingTop + graphHeight - ((item.value || 0) / maxVal) * graphHeight;
          const y2 = hasLine2 ? paddingTop + graphHeight - ((item.value2 || 0) / maxVal) * graphHeight : 0;

          return (
            <g key={idx}>
              {/* Dot 1 */}
              <circle cx={x} cy={y1} r="4" fill={colors[0 % colors.length]} stroke="var(--bg-card)" strokeWidth="1.5" style={{ cursor: 'pointer' }}>
                <title>{item.label}: {new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR' }).format(item.value)}</title>
              </circle>

              {/* Dot 2 */}
              {hasLine2 && (
                <circle cx={x} cy={y2} r="4" fill={colors[1 % colors.length]} stroke="var(--bg-card)" strokeWidth="1.5" style={{ cursor: 'pointer' }}>
                  <title>{item.label} (Allotted/P2): {new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR' }).format(item.value2)}</title>
                </circle>
              )}

              {/* X Label */}
              <text x={x} y={chartHeight - paddingBottom + 16} fill="var(--text-secondary)" fontSize="9" textAnchor="middle">
                {item.label.length > 10 ? item.label.substring(0, 9) + '..' : item.label}
              </text>
            </g>
          );
        })}

        {/* X Axis line */}
        <line x1={paddingLeft} y1={chartHeight - paddingBottom} x2={chartWidth - paddingRight} y2={chartHeight - paddingBottom} stroke="var(--border-color)" />
      </svg>
    </div>
  );
}


const BUDGET_COLUMNS = [
  'Year',
  'Office ID',
  'Office Name',
  'HOA',
  'HOA Description',
  'Allocation Type',
  'Allotted Budget (A)',
  'Reallotted Budget (B)',
  'Distributed Budget (C)',
  'Transferred Budget (D)',
  'Re-Appropritaion Receipt (E)',
  'Re-Appropritaion Transferred (F)',
  'Reserved Budget (G)',
  'Consumed Budget (H)',
  'Consumable Budget (I)',
  'Liability (J)',
  'Approver Remarks'
];

const ELEKHA_COLUMNS = [
  'Month',
  'DDO Code',
  'HO',
  'Division',
  'Region',
  'TE Number',
  'Txn Date',
  'HOA',
  'Description',
  'Receipt (Rs.)',
  'Payment (Rs.)',
  'Remark'
];

const OBJECT_HEADS = [
  { code: '01', title: 'Salaries' },
  { code: '02', title: 'Wages' },
  { code: '04', title: 'Pensionary Charges' },
  { code: '05', title: 'Rewards' },
  { code: '06', title: 'Medical Treatment' },
  { code: '07', title: 'Allowances' },
  { code: '08', title: 'Leave Travel Concession' },
  { code: '09', title: 'Training Expenses' },
  { code: '11', title: 'Domestic Travel Expenses' },
  { code: '12', title: 'Foreign Travel Expenses' },
  { code: '13', title: 'Office Expenses' },
  { code: '14', title: 'Rent, Rates and Taxes for Land and Buildings' },
  { code: '16', title: 'Printing and Publication' },
  { code: '18', title: 'Rent for Others' },
  { code: '19', title: 'Digital Equipment' },
  { code: '21', title: 'Material and Supplies' },
  { code: '24', title: 'Fuels and Lubricants' },
  { code: '25', title: 'Advertising and Publicity' },
  { code: '26', title: 'Advertising and Publicity' },
  { code: '27', title: 'Minor Civil and Electric Works' },
  { code: '28', title: 'Professional Services' },
  { code: '29', title: 'Repair and Maintenance' },
  { code: '30', title: 'Awards and Prizes' },
  { code: '31', title: 'Grants-in-aid-General' },
  { code: '39', title: 'Bank and Agency Charges' },
  { code: '49', title: 'Other Revenue Expenditure' },
  { code: '51', title: 'Motor Vehicles' },
  { code: '52', title: 'Machinery and Equipment' },
  { code: '55', title: 'Loans and Advances' },
  { code: '64', title: 'Writes Off of Losses' },
  { code: '70', title: 'Deduct-Recoveries of Overpayments' },
  { code: '71', title: 'Information, Computer, Telecommunications (ICT) Equipment' },
  { code: '72', title: 'Buildings and Structures' },
  { code: '73', title: 'Infrastructural Assets' },
  { code: '74', title: 'Furniture and Fixtures' },
  { code: '75', title: 'Upgradation/Procurement of Heritage Assets and Not Elsewhere Classified (n.e.c.)' },
  { code: '77', title: 'Other Fixed Assets' }
];

const DEFAULT_SCHEME_HOAS = [
  '520100104230052',
  '520100104230071',
  '520100104230174',
  '520100101030451',
  '520100104080152',
  '320102103030318',
  '320102101160049',
  '320102103030324',
  '520100104690052',
  '520100104690071',
  '520100104690072',
  '520100104690074',
  '320101101020226',
  '520100104700071',
  '320101001030113',
  '320101001030126',
  '320101001030134',
  '320102003020213',
  '320102003020109',
  '320101001010112',
  '320102003020211',
  '520100101020072',
  '520100101020073',
  '320105053010127',
  '520100104640771',
  '520100003020071'
];

export default function App() {
  // Global / Navigation State
  const [activeTab, setActiveTab] = useState(() => {
    const saved = sessionStorage.getItem('cebar_tab');
    return saved || 'budget';
  });

  useEffect(() => {
    sessionStorage.setItem('cebar_tab', activeTab);
  }, [activeTab]);
  const [theme, setTheme] = useState('dark');
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState(null);
  const [sqlMigrationWarning, setSqlMigrationWarning] = useState('');

  // Authentication State
  const [currentUser, setCurrentUser] = useState(() => {
    const saved = localStorage.getItem('cebar_user');
    return saved ? JSON.parse(saved) : null;
  });
  const [isLoggedIn, setIsLoggedIn] = useState(() => {
    return !!localStorage.getItem('cebar_user');
  });
  const [loginUserId, setLoginUserId] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [loginError, setLoginError] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [showUserTooltip, setShowUserTooltip] = useState(false);

  // Force Password Change State
  const [newPassword, setNewPassword] = useState('');
  const [confirmNewPassword, setConfirmNewPassword] = useState('');
  const [passwordChangeError, setPasswordChangeError] = useState('');

  // Voluntary Password Change State
  const [showChangePasswordModal, setShowChangePasswordModal] = useState(false);
  const [vCurrentPassword, setVCurrentPassword] = useState('');
  const [vNewPassword, setVNewPassword] = useState('');
  const [vConfirmNewPassword, setVConfirmNewPassword] = useState('');
  const [vPasswordChangeError, setVPasswordChangeError] = useState('');

  // User Management State (SA only)
  const [usersList, setUsersList] = useState([]);
  const [showUserModal, setShowUserModal] = useState(false);
  const [manageUserId, setManageUserId] = useState('');
  const [manageName, setManageName] = useState('');
  const [manageMobileNo, setManageMobileNo] = useState('');
  const [manageOffice, setManageOffice] = useState('');
  const [manageType, setManageType] = useState('View');
  const [isEditingUser, setIsEditingUser] = useState(false);
  const [userManagementError, setUserManagementError] = useState('');
  const [manageOffices, setManageOffices] = useState([]);
  const [manageRights, setManageRights] = useState([]);
  const [officeSearchQuery, setOfficeSearchQuery] = useState('');

  // Database Synchronization State (SA only)
  const [syncTable, setSyncTable] = useState('Budget'); // 'Budget' or 'e-Lekha'
  const [syncFile, setSyncFile] = useState(null);
  const [syncHeaders, setSyncHeaders] = useState([]);
  const [parsedRows, setParsedRows] = useState([]);
  const [columnMapping, setColumnMapping] = useState({});
  const [syncMode, setSyncMode] = useState('append'); // 'append' or 'replace'
  const [isSyncing, setIsSyncing] = useState(false);
  const [syncProgress, setSyncProgress] = useState('');
  const [syncError, setSyncError] = useState('');
  const [syncSuccess, setSyncSuccess] = useState(false);
  const [fileInputKey, setFileInputKey] = useState(Date.now());
  const [syncReportDate, setSyncReportDate] = useState(() => {
    const d = new Date();
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${d.getFullYear()}-${month}-${day}`;
  });
  const [reportMetadata, setReportMetadata] = useState([]);

  // Parsed Datasets (Lazy-loaded per tab after login to minimize egress)
  const [elekhaData, setElekhaData] = useState([]); // Revenue / legacy raw rows when needed
  const [budgetData, setBudgetData] = useState([]);
  const [elekhaBudgetSummary, setElekhaBudgetSummary] = useState([]);
  const [elekhaConsolidatedData, setElekhaConsolidatedData] = useState([]);
  const [hoaList, setHoaList] = useState([]);
  const [officeMapping, setOfficeMapping] = useState([]);
  const [ddoMappingList, setDdoMappingList] = useState([]);
  const [lookupMaps, setLookupMaps] = useState(null);
  const [mappingsLoaded, setMappingsLoaded] = useState(false);
  const [budgetLoaded, setBudgetLoaded] = useState(false);
  const [isBudgetLoading, setIsBudgetLoading] = useState(false);
  const [elekhaConsolidatedLoaded, setElekhaConsolidatedLoaded] = useState(false);
  const [isElekhaLoading, setIsElekhaLoading] = useState(false);
  const [revenueLoadedKey, setRevenueLoadedKey] = useState('');
  const [isRevenueLoading, setIsRevenueLoading] = useState(false);

  // View modes (Consolidated by default)
  const [budgetViewMode, setBudgetViewMode] = useState('consolidated'); // 'consolidated' | 'detailed'
  const [expandedBudgetOffices, setExpandedBudgetOffices] = useState({});
  const [elekhaViewMode, setElekhaViewMode] = useState('consolidated'); // 'consolidated' | 'detailed'
  const [expandedElekhaGroups, setExpandedElekhaGroups] = useState({});

  // On-demand transaction drilldown cache for Budget '+' and e-Lekha Consolidated '+'
  const [elekhaTxnCache, setElekhaTxnCache] = useState({});

  // Detailed e-Lekha Server-Side Pagination State
  const [elekhaDetailedRows, setElekhaDetailedRows] = useState([]);
  const [elekhaDetailedTotal, setElekhaDetailedTotal] = useState(0);
  const [elekhaDetailedKpis, setElekhaDetailedKpis] = useState({ totalReceipts: 0, totalPayments: 0 });
  const [elekhaDetailedLoading, setElekhaDetailedLoading] = useState(false);
  const [elekhaDetailMonth, setElekhaDetailMonth] = useState('All');
  const [elekhaDetailHo, setElekhaDetailHo] = useState('All');
  const [elekhaDetailDivision, setElekhaDetailDivision] = useState('All');
  const [elekhaDebouncedSearch, setElekhaDebouncedSearch] = useState('');

  // Filter Dropdowns Lists
  const [uniqueMonths, setUniqueMonths] = useState([]);
  const [uniqueRegions, setUniqueRegions] = useState([]);

  // Month selected for standard views (April 2026, May 2026, etc.)
  const [selectedMonth, setSelectedMonth] = useState('All');

  // e-Lekha Tab Filters & Pagination
  const [elekhaSearch, setElekhaSearch] = useState('');
  const [filterRegion, setFilterRegion] = useState('All');
  const [filterDdoCode, setFilterDdoCode] = useState('');
  const [filterHoa, setFilterHoa] = useState('');
  const [elekhaPage, setElekhaPage] = useState(0);
  const [elekhaRowsPerPage, setElekhaRowsPerPage] = useState(50);

  // Budget Tab Filters & Pagination
  const [budgetSearch, setBudgetSearch] = useState('');
  const [exportMenuOpen, setExportMenuOpen] = useState(false);
  const [elekhaExportMenuOpen, setElekhaExportMenuOpen] = useState(false);
  const [revenueExportMenuOpen, setRevenueExportMenuOpen] = useState(false);
  const [balanceType, setBalanceType] = useState('elekha'); // 'elekha' (default) or 'apt'
  const [isTabProcessing, setIsTabProcessing] = useState(false);

  // Switch tab with a "Processing... Please Wait" overlay while the new tab renders
  const switchTab = useCallback((tab) => {
    if (tab === activeTab) return;
    setIsTabProcessing(true);
    // let the overlay paint first, then do the (heavy) tab render
    setTimeout(() => {
      setActiveTab(tab);
      setTimeout(() => setIsTabProcessing(false), 500);
    }, 80);
  }, [activeTab]);
  const [budgetObjectHead, setBudgetObjectHead] = useState('All');
  const [budgetPage, setBudgetPage] = useState(0);
  const [budgetRowsPerPage, setBudgetRowsPerPage] = useState(50);

  // Scheme & Non-Scheme Fund State
  const [schemeHoaList, setSchemeHoaList] = useState([]);
  const [schemeConsumedSource, setSchemeConsumedSource] = useState('elekha'); // 'elekha' or 'apt'
  const [fundFilter, setFundFilter] = useState('all'); // 'all', 'scheme', 'non-scheme'

  // Table Wrapper Refs for synchronized top scrollbar & sticky headers
  const budgetTableWrapperRef = useRef(null);
  const elekhaTableWrapperRef = useRef(null);
  const revenueTableWrapperRef = useRef(null);

  // Vertical Revenue Report Controls
  const [revenueType, setRevenueType] = useState('Month'); // 'Month' / 'Day'
  const [p1From, setP1From] = useState('');
  const [p1To, setP1To] = useState('');
  const [p2From, setP2From] = useState('');
  const [p2To, setP2To] = useState('');

  // Custom Date range filters (when Day type is active)
  const [p1FromDate, setP1FromDate] = useState('2026-04-01');
  const [p1ToDate, setP1ToDate] = useState('2026-04-30');
  const [p2FromDate, setP2FromDate] = useState('2026-04-01');
  const [p2ToDate, setP2ToDate] = useState('2026-05-31');

  const [reportType, setReportType] = useState('Detail'); // 'Detail' / 'Summary'
  const [groupBy, setGroupBy] = useState('ho'); // 'ho' / 'division' / 'region'
  const [generatedConfig, setGeneratedConfig] = useState(null);

  // Expanded Budget rows
  const [expandedBudgetRows, setExpandedBudgetRows] = useState({});

  // Column header dropdown checklist filters
  const [budgetColumnFilters, setBudgetColumnFilters] = useState({});
  const [elekhaColumnFilters, setElekhaColumnFilters] = useState({});
  const [revenueColumnFilters, setRevenueColumnFilters] = useState({});

  // Search by percentage consumed
  const [pctSearchVal, setPctSearchVal] = useState('');
  const [pctSearchType, setPctSearchType] = useState('apt'); // 'apt' / 'elekha'

  // Analysis Mode State
  const [isAnalysisMode, setIsAnalysisMode] = useState(false);
  const [selectedAnalysisType, setSelectedAnalysisType] = useState('all'); // 'all', 'over', 'under', 'no_allotment'

  // Chart Mode State for Budget
  const [isChartMode, setIsChartMode] = useState(false);
  const [selectedChartType, setSelectedChartType] = useState('pie'); // 'pie', 'bar', 'line'
  const [selectedChartGroupBy, setSelectedChartGroupBy] = useState('region'); // 'region', 'status', 'hoa'
  const [selectedChartMetric, setSelectedChartMetric] = useState('consumed'); // 'consumed', 'alloted', 'elekha'

  // Chart Mode State for Vertical Revenue
  const [isRevenueChartMode, setIsRevenueChartMode] = useState(false);
  const [selectedRevenueChartType, setSelectedRevenueChartType] = useState('bar'); // 'bar', 'line', 'pie'

  const [budgetPageInput, setBudgetPageInput] = useState('1');
  const [elekhaPageInput, setElekhaPageInput] = useState('1');

  useEffect(() => {
    setBudgetPageInput(String(budgetPage + 1));
  }, [budgetPage]);

  useEffect(() => {
    setElekhaPageInput(String(elekhaPage + 1));
  }, [elekhaPage]);

  // Theme Effect
  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  // Helper to fetch rows from a table using parallel chunked pagination with explicit column selection
  const fetchTableRows = useCallback(async (tableName, selectColumns = '*') => {
    const limit = 1000;
    const { count, error: countError } = await supabase
      .from(tableName)
      .select(selectColumns, { count: 'exact', head: true });

    if (countError) throw countError;
    const totalRows = count || 0;
    if (totalRows === 0) return [];

    const pages = Math.ceil(totalRows / limit);
    const results = [];
    const batchSize = 15;
    const tablesWithId = ['e-Lekha', 'Budget', 'Revenue DDO Mapping', 'users'];
    const shouldOrderById = tablesWithId.includes(tableName);

    for (let batchStart = 0; batchStart < pages; batchStart += batchSize) {
      const batchEnd = Math.min(batchStart + batchSize, pages);
      const batchPromises = [];

      for (let i = batchStart; i < batchEnd; i++) {
        const from = i * limit;
        const to = from + limit - 1;

        const fetchChunkWithRetry = async (retries = 3) => {
          for (let attempt = 0; attempt < retries; attempt++) {
            try {
              let query = supabase.from(tableName).select(selectColumns);
              if (shouldOrderById) {
                query = query.order('id', { ascending: true });
              }
              const { data, error } = await query.range(from, to);
              if (error) throw error;
              if (data) return data;
            } catch (err) {
              if (attempt === retries - 1) throw err;
              await new Promise(resolve => setTimeout(resolve, 500 * (attempt + 1)));
            }
          }
          return [];
        };

        batchPromises.push(fetchChunkWithRetry());
      }

      const batchResults = await Promise.all(batchPromises);
      results.push(...batchResults.flat());
    }
    return results;
  }, []);

  const convertDbRowsToStrings = useCallback((rows) => {
    return (rows || []).map(row => {
      const obj = {};
      for (const [key, value] of Object.entries(row)) {
        if (value === null || value === undefined) {
          obj[key] = '';
        } else {
          obj[key] = String(value).trim();
        }
      }
      return obj;
    });
  }, []);

  const normName = useCallback((v) => {
    if (!v) return '';
    return String(v).trim().toLowerCase().replace(/\s+/g, ' ').replace(/\.+$/, '');
  }, []);

  // 1. Load small mapping & metadata tables ONLY after login
  useEffect(() => {
    if (!isLoggedIn || mappingsLoaded) return;
    let cancelled = false;

    async function loadMappings() {
      try {
        setIsLoading(true);
        setError(null);

        const [rawHoaList, rawMapping, rawDdoMapping, rawMetadata, rawSchemeHoa] = await Promise.all([
          fetchTableRows('Revenue_hoa'),
          fetchTableRows('office_mapping'),
          fetchTableRows('Revenue DDO Mapping'),
          fetchTableRows('report_metadata').catch(err => {
            console.warn('report_metadata table not found or failed to load:', err);
            return [];
          }),
          fetchTableRows('Scheme_HOA')
            .catch(() => fetchTableRows('Scheme HOA'))
            .catch(() => fetchTableRows('scheme_hoa'))
            .catch(() => fetchTableRows('scheme HOA'))
            .catch(err => {
              console.warn('Scheme_HOA table not found or failed to load:', err);
              return [];
            })
        ]);

        if (cancelled) return;

        const hoas = convertDbRowsToStrings(rawHoaList);
        const mapping = convertDbRowsToStrings(rawMapping);
        const ddoMap = convertDbRowsToStrings(rawDdoMapping);
        const metadata = convertDbRowsToStrings(rawMetadata);
        const schemeHoas = convertDbRowsToStrings(rawSchemeHoa || []);

        const schemeHoaSet = new Set();
        schemeHoas.forEach(r => {
          const code = String(r['Scheme HOA'] || r['Scheme_HOA'] || r['scheme hoa'] || r['scheme_hoa'] || r['HOA'] || r['HOA Code'] || Object.values(r)[0] || '').trim();
          if (code && !isNaN(code)) {
            schemeHoaSet.add(code);
          }
        });
        if (schemeHoaSet.size === 0) {
          DEFAULT_SCHEME_HOAS.forEach(code => schemeHoaSet.add(code));
        }

        const officeIdToNameMap = {};
        const officeIdToRegionMap = {};
        const officeNameToRegionMap = {};
        mapping.forEach(m => {
          const id = String(m['Office ID'] || m['office_id'] || m['Office_ID'] || '').trim();
          const rawName = String(m['Office Name'] || m['office_name'] || m['Office_Name'] || '').trim();
          const rawReg = String(m['Region'] || m['region'] || '').trim();
          const n = normName(rawName);
          if (id) {
            officeIdToNameMap[id] = rawName;
            if (rawReg) officeIdToRegionMap[id] = rawReg;
          }
          if (n && rawReg) {
            officeNameToRegionMap[n] = rawReg;
          }
        });

        const ddoCodeMap = {};
        ddoMap.forEach(d => {
          const rawCode = String(d['DDO Code'] || d['ddo_code'] || d['DDO_Code'] || '').trim();
          const ho = String(d['HO'] || d['ho'] || '').trim();
          const division = String(d['Division'] || d['division'] || '').trim();
          const region = String(d['Region'] || d['region'] || '').trim();
          if (rawCode) {
            const cleanCode = rawCode.split('.')[0];
            const unpadded = cleanCode.replace(/^0+/, '') || '0';
            const entry = { ho, division, region, ddoCode: cleanCode };
            ddoCodeMap[cleanCode] = entry;
            ddoCodeMap[unpadded] = entry;
            ddoCodeMap[cleanCode.padStart(6, '0')] = entry;
          }
        });

        const descToHoaMap = {};
        hoas.forEach(item => {
          const code = item['HOA Code'];
          const desc = item['Description']?.toLowerCase();
          if (code && desc) {
            descToHoaMap[desc] = code;
          }
        });

        const regionsSet = new Set();
        mapping.forEach(m => { if (m.Region) regionsSet.add(m.Region.trim()); });
        ddoMap.forEach(d => { if (d.Region) regionsSet.add(d.Region.trim()); });

        setHoaList(hoas);
        setOfficeMapping(mapping);
        setDdoMappingList(ddoMap);
        setReportMetadata(metadata);
        setSchemeHoaList(schemeHoas);
        setUniqueRegions(Array.from(regionsSet).sort());
        setLookupMaps({
          officeIdToNameMap,
          officeIdToRegionMap,
          officeNameToRegionMap,
          ddoCodeMap,
          descToHoaMap,
          schemeHoaArray: Array.from(schemeHoaSet)
        });
        setMappingsLoaded(true);
        setIsLoading(false);
      } catch (err) {
        if (cancelled) return;
        console.error("Error loading Supabase mapping data:", err);
        setError("Error: Failed to retrieve mapping data from Supabase database.");
        setIsLoading(false);
      }
    }

    loadMappings();
    return () => { cancelled = true; };
  }, [isLoggedIn, mappingsLoaded, fetchTableRows, convertDbRowsToStrings, normName]);

  // 2. Lazy-load Budget Report data + consolidated e-Lekha Budget Summary (~1,471 rows instead of 172k+)
  useEffect(() => {
    if (!isLoggedIn || !mappingsLoaded || !lookupMaps || activeTab !== 'budget' || budgetLoaded) return;
    let cancelled = false;

    async function loadBudgetTabData() {
      try {
        setIsBudgetLoading(true);
        const budgetSelectCols = '"Office ID","Office Name","HOA","HOA Description","Allotted Budget (A)","Reallotted Budget (B)","Distributed Budget (C)","Transferred Budget (D)","Re-Appropritaion Receipt (E)","Re-Appropritaion Transferred (F)","Reserved Budget (G)","Consumed Budget (H)"';

        const [rawBudget, rawElekhaBudgetSummary] = await Promise.all([
          fetchTableRows('Budget', budgetSelectCols),
          fetchTableRows('elekha_budget_summary').catch(err => {
            console.warn('elekha_budget_summary not found:', err);
            setSqlMigrationWarning('Consolidated database views are not installed yet. Please run supabase_optimization.sql in your Supabase SQL Editor to enable e-Lekha consolidated summaries and drilldowns.');
            return [];
          })
        ]);

        if (cancelled) return;

        const budgetRaw = convertDbRowsToStrings(rawBudget);
        const { officeIdToNameMap, officeIdToRegionMap, officeNameToRegionMap, descToHoaMap, schemeHoaArray } = lookupMaps;
        const schemeHoaSet = new Set(schemeHoaArray);

        const budget = budgetRaw.map(row => {
          const officeId = String(row['Office ID'] || '').trim();
          const rawOfficeName = String(row['Office Name'] || '').trim();
          const officeName = officeIdToNameMap[officeId] || rawOfficeName || '';

          const region = officeIdToRegionMap[officeId] ||
            officeNameToRegionMap[normName(officeName)] ||
            officeNameToRegionMap[normName(rawOfficeName)] ||
            row['Region'] || '';

          let hoa = String(row['HOA'] || '').trim();
          if (hoa.includes('E') || hoa.includes('e')) {
            const descLower = row['HOA Description']?.toLowerCase();
            if (descToHoaMap[descLower]) {
              hoa = descToHoaMap[descLower];
            }
          }

          const isScheme = schemeHoaSet.has(hoa) || Array.from(schemeHoaSet).some(s => hoa.startsWith(s) || s.startsWith(hoa));

          return {
            'Office ID': officeId,
            'Name of Unit (HO/Division)': officeName,
            'Region': region,
            'HOA': hoa,
            'Description': row['HOA Description'] || '',
            'APT Alloted': String(
              parseNumber(row['Allotted Budget (A)']) +
              parseNumber(row['Reallotted Budget (B)']) -
              parseNumber(row['Distributed Budget (C)']) -
              parseNumber(row['Transferred Budget (D)']) +
              parseNumber(row['Re-Appropritaion Receipt (E)']) -
              parseNumber(row['Re-Appropritaion Transferred (F)']) +
              parseNumber(row['Reserved Budget (G)'])
            ),
            'APT Consumed': row['Consumed Budget (H)'] || '0',
            'isScheme': isScheme
          };
        });

        const summaryRows = (rawElekhaBudgetSummary || []).map(r => {
          const ho = String(r.ho || '').trim();
          const hoNorm = normName(ho);
          const mappedReg = officeNameToRegionMap[hoNorm] || String(r.region || '').trim();
          return {
            ho_lower: String(r.ho_lower || ho.toLowerCase()).trim(),
            hoa_lower: String(r.hoa_lower || String(r.hoa || '').toLowerCase()).trim(),
            ho,
            hoa: String(r.hoa || '').trim(),
            region: mappedReg,
            description: String(r.description || '').trim(),
            total_receipt: Number(r.total_receipt || 0),
            total_payment: Number(r.total_payment || 0),
            txn_count: Number(r.txn_count || 0)
          };
        });

        setBudgetData(budget);
        setElekhaBudgetSummary(summaryRows);
        setBudgetLoaded(true);
      } catch (err) {
        console.error('Error loading budget tab data:', err);
        setError('Error: Failed to retrieve Budget Report data from Supabase.');
      } finally {
        if (!cancelled) setIsBudgetLoading(false);
      }
    }

    loadBudgetTabData();
    return () => { cancelled = true; };
  }, [isLoggedIn, mappingsLoaded, lookupMaps, activeTab, budgetLoaded, fetchTableRows, convertDbRowsToStrings, normName]);

  // Helper to enrich summary/raw e-Lekha rows with Region & Vertical Revenue fields
  const enrichElekhaRow = useCallback((row) => {
    if (!lookupMaps) return row;
    const { officeNameToRegionMap, ddoCodeMap } = lookupMaps;
    const rawDdo = String(row['DDO Code'] || row['ddo_code'] || '').trim();
    const cleanDdo = rawDdo.split('.')[0];
    const unpaddedDdo = cleanDdo.replace(/^0+/, '') || '0';
    const ddo = ddoCodeMap[cleanDdo] || ddoCodeMap[unpaddedDdo] || ddoCodeMap[cleanDdo.padStart(6, '0')];

    const hoNorm = normName(row.HO);
    const divNorm = normName(row.Division);
    const ddoHoNorm = ddo ? normName(ddo.ho) : '';
    const ddoDivNorm = ddo ? normName(ddo.division) : '';

    const officeRegion =
      officeNameToRegionMap[hoNorm] ||
      officeNameToRegionMap[divNorm] ||
      (ddoHoNorm ? officeNameToRegionMap[ddoHoNorm] : '') ||
      (ddoDivNorm ? officeNameToRegionMap[ddoDivNorm] : '') ||
      (ddo ? ddo.region : '') ||
      row.Region ||
      '';

    return {
      ...row,
      SourceRegion: row.Region,
      Region: officeRegion,
      VR_DDO: ddo ? ddo.ddoCode : cleanDdo,
      VR_HO: ddo ? ddo.ho : (row.HO || ''),
      VR_Division: ddo ? ddo.division : (row.Division || ''),
      VR_Region: ddo ? ddo.region : (officeRegion || row.Region || '')
    };
  }, [lookupMaps, normName]);

  // 3. Lazy-load Consolidated e-Lekha Summary (Month + HO + Division + HOA, ~2,800 rows)
  useEffect(() => {
    if (!isLoggedIn || !mappingsLoaded || !lookupMaps || activeTab !== 'elekha' || elekhaConsolidatedLoaded) return;
    let cancelled = false;

    async function loadElekhaConsolidated() {
      try {
        setIsElekhaLoading(true);
        const rawSummary = await fetchTableRows('elekha_consolidated_summary').catch(err => {
          console.warn('elekha_consolidated_summary not found:', err);
          setSqlMigrationWarning('Consolidated database views are not installed yet. Please run supabase_optimization.sql in your Supabase SQL Editor to enable consolidated e-Lekha & paginated views.');
          return [];
        });

        if (cancelled) return;

        const mapped = (rawSummary || []).map(r => {
          const base = {
            Month: String(r.Month || '').trim(),
            HO: String(r.HO || '').trim(),
            Division: String(r.Division || '').trim(),
            HOA: String(r.HOA || '').trim(),
            Region: String(r.Region || '').trim(),
            'DDO Code': String(r['DDO Code'] || '').trim(),
            Description: String(r.Description || '').trim(),
            totalReceipt: Number(r.total_receipt || 0),
            totalPayment: Number(r.total_payment || 0),
            netDiff: Number(r.total_receipt || 0) - Number(r.total_payment || 0),
            txnCount: Number(r.txn_count || 0)
          };
          return enrichElekhaRow(base);
        });

        const sortedMonths = getSortedUniqueMonths(mapped);
        if (sortedMonths.length > 0) {
          setUniqueMonths(sortedMonths);
        }

        setElekhaConsolidatedData(mapped);
        setElekhaConsolidatedLoaded(true);
      } catch (err) {
        console.error('Error loading consolidated e-Lekha:', err);
      } finally {
        if (!cancelled) setIsElekhaLoading(false);
      }
    }

    loadElekhaConsolidated();
    return () => { cancelled = true; };
  }, [isLoggedIn, mappingsLoaded, lookupMaps, activeTab, elekhaConsolidatedLoaded, fetchTableRows, enrichElekhaRow]);

  // Debounce global search for server-side Detailed e-Lekha mode
  useEffect(() => {
    const timer = setTimeout(() => {
      setElekhaDebouncedSearch(elekhaSearch);
    }, 350);
    return () => clearTimeout(timer);
  }, [elekhaSearch]);

  // 4. Server-side paginated Detailed e-Lekha fetcher
  useEffect(() => {
    if (!isLoggedIn || !mappingsLoaded || activeTab !== 'elekha' || elekhaViewMode !== 'detailed') return;
    let cancelled = false;

    async function loadDetailedElekhaPage() {
      try {
        setElekhaDetailedLoading(true);
        let allowedHos = null;
        if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
          const hoNames = new Set();
          officeMapping.forEach(m => {
            const id = String(m['Office ID'] || m['office_id'] || '').trim();
            const name = String(m['Office Name'] || m['office_name'] || '').trim().toLowerCase();
            if (id && name && currentUser.offices.includes(id)) {
              hoNames.add(name);
            }
          });
          allowedHos = Array.from(hoNames);
        }

        const { data, error: rpcErr } = await supabase.rpc('get_elekha_detailed_page', {
          p_search: elekhaDebouncedSearch || '',
          p_month: elekhaDetailMonth || 'All',
          p_region: filterRegion || 'All',
          p_ddo: filterDdoCode.trim() || '',
          p_ho: elekhaDetailHo || 'All',
          p_division: elekhaDetailDivision || 'All',
          p_hoa: filterHoa.trim() || '',
          p_allowed_hos: allowedHos,
          p_limit: elekhaRowsPerPage,
          p_offset: elekhaPage * elekhaRowsPerPage
        });

        if (rpcErr) throw rpcErr;
        if (cancelled) return;

        const payload = data || {};
        const rows = Array.isArray(payload.rows) ? payload.rows.map(enrichElekhaRow) : [];
        setElekhaDetailedRows(rows);
        setElekhaDetailedTotal(Number(payload.total_count || 0));
        setElekhaDetailedKpis({
          totalReceipts: Number(payload.total_receipt || 0),
          totalPayments: Number(payload.total_payment || 0)
        });
        setSqlMigrationWarning('');
      } catch (err) {
        if (cancelled) return;
        console.error('Error loading detailed e-Lekha page:', err);
        const msg = String(err?.message || err || '');
        const isMissingRpc = err?.code === '42883' || err?.code === 'PGRST202' || msg.includes('Could not find the function') || msg.includes('does not exist');
        setSqlMigrationWarning(
          isMissingRpc
            ? 'Detailed server-side pagination RPC is not available yet. Please run supabase_optimization.sql in Supabase SQL Editor.'
            : `Failed to load detailed e-Lekha page: ${msg}`
        );
      } finally {
        if (!cancelled) setElekhaDetailedLoading(false);
      }
    }

    loadDetailedElekhaPage();
    return () => { cancelled = true; };
  }, [
    isLoggedIn,
    mappingsLoaded,
    activeTab,
    elekhaViewMode,
    elekhaDebouncedSearch,
    elekhaDetailMonth,
    filterRegion,
    filterDdoCode,
    elekhaDetailHo,
    elekhaDetailDivision,
    filterHoa,
    elekhaPage,
    elekhaRowsPerPage,
    currentUser,
    officeMapping,
    enrichElekhaRow
  ]);

  // 5. Lazy-load Vertical Revenue data ONLY when Revenue tab is opened
  useEffect(() => {
    if (!isLoggedIn || !mappingsLoaded || !lookupMaps || activeTab !== 'revenue' || IS_VERTICAL_REVENUE_UNDER_MAINTENANCE) return;
    let cancelled = false;

    const revType = generatedConfig ? generatedConfig.type : 'Month';
    const targetKey = revType === 'Month'
      ? 'Month'
      : `Day_${generatedConfig?.p1FromDate}_${generatedConfig?.p1ToDate}_${generatedConfig?.p2FromDate}_${generatedConfig?.p2ToDate}`;

    if (revenueLoadedKey === targetKey) return;

    async function loadRevenueData() {
      try {
        setIsRevenueLoading(true);
        const pliRpliDetails = hoaList
          .filter(item => ['PLI', 'PLI Direct Cost', 'RPLI', 'RPLI Direct Cost'].includes(item.Category))
          .map(item => item['HOA Code']?.trim());

        let rawRows = [];
        if (revType === 'Month') {
          rawRows = await fetchTableRows('elekha_revenue_month_summary');
        } else {
          const { data, error: rpcErr } = await supabase.rpc('get_elekha_revenue_by_dates', {
            p_p1_from: generatedConfig.p1FromDate,
            p_p1_to: generatedConfig.p1ToDate,
            p_p2_from: generatedConfig.p2FromDate,
            p_p2_to: generatedConfig.p2ToDate
          });
          if (rpcErr) throw rpcErr;
          rawRows = data || [];
        }

        if (cancelled) return;

        const mapped = rawRows.map(row => {
          const originalHoa = String(row.HOA || '').trim();
          let mappedHoa = originalHoa;
          const matchedDetailCode = pliRpliDetails.find(code => originalHoa.startsWith(code));
          if (matchedDetailCode) {
            mappedHoa = matchedDetailCode;
          }
          return enrichElekhaRow({
            Month: String(row.Month || '').trim(),
            'Txn Date': String(row['Txn Date'] || '').trim(),
            'DDO Code': String(row['DDO Code'] || '').trim(),
            HO: String(row.HO || '').trim(),
            Division: String(row.Division || '').trim(),
            Region: String(row.Region || '').trim(),
            HOA: originalHoa,
            MappedHOA: mappedHoa,
            'Receipt (Rs.)': String(row.total_receipt ?? row['Receipt (Rs.)'] ?? '0'),
            'Payment (Rs.)': String(row.total_payment ?? row['Payment (Rs.)'] ?? '0')
          });
        });

        const sortedMonths = getSortedUniqueMonths(mapped);
        if (sortedMonths.length > 0) {
          setUniqueMonths(sortedMonths);
          if (!generatedConfig) {
            setP1From(sortedMonths[0]);
            setP1To(sortedMonths[0]);
            setP2From(sortedMonths[0]);
            setP2To(sortedMonths[sortedMonths.length - 1]);
            setGeneratedConfig({
              type: 'Month',
              p1From: sortedMonths[0],
              p1To: sortedMonths[0],
              p2From: sortedMonths[0],
              p2To: sortedMonths[sortedMonths.length - 1],
              p1FromDate: '2026-04-01',
              p1ToDate: '2026-04-30',
              p2FromDate: '2026-04-01',
              p2ToDate: '2026-05-31',
              reportType: 'Detail',
              groupBy: 'ho'
            });
          }
        }

        setElekhaData(mapped);
        setRevenueLoadedKey(targetKey);
      } catch (err) {
        if (cancelled) return;
        console.error('Error loading Vertical Revenue summary:', err);
        const msg = String(err?.message || err || '');
        const isMissing = err?.code === '42P01' || err?.code === '42883' || err?.code === 'PGRST202' || err?.code === 'PGRST205' || msg.includes('does not exist') || msg.includes('Could not find');
        setSqlMigrationWarning(
          isMissing
            ? 'Vertical Revenue summary views are not installed yet. Please run supabase_optimization.sql in Supabase SQL Editor.'
            : `Failed to load Vertical Revenue summary: ${msg}`
        );
      } finally {
        if (!cancelled) setIsRevenueLoading(false);
      }
    }

    loadRevenueData();
    return () => { cancelled = true; };
  }, [isLoggedIn, mappingsLoaded, lookupMaps, activeTab, generatedConfig, revenueLoadedKey, hoaList, fetchTableRows, enrichElekhaRow]);

  // On-demand transaction fetcher for Budget '+' expand
  const fetchBudgetRowTxns = useCallback(async (ho, hoa) => {
    const cacheKey = `budget_${String(ho || '').trim().toLowerCase()}_${String(hoa || '').trim().toLowerCase()}`;
    if (elekhaTxnCache[cacheKey]?.loaded || elekhaTxnCache[cacheKey]?.loading) return;

    setElekhaTxnCache(prev => ({
      ...prev,
      [cacheKey]: { loading: true, loaded: false, rows: [], error: null }
    }));

    try {
      const { data, error: rpcErr } = await supabase.rpc('get_elekha_txns_for_budget', {
        p_ho: String(ho || '').trim(),
        p_hoa: String(hoa || '').trim(),
        p_limit: 500
      });
      if (rpcErr) throw rpcErr;
      setElekhaTxnCache(prev => ({
        ...prev,
        [cacheKey]: { loading: false, loaded: true, rows: data || [], error: null }
      }));
    } catch (err) {
      console.error('Error fetching budget row transactions:', err);
      setElekhaTxnCache(prev => ({
        ...prev,
        [cacheKey]: { loading: false, loaded: false, rows: [], error: err.message || 'Failed to load transactions' }
      }));
    }
  }, [elekhaTxnCache]);

  // On-demand transaction fetcher for Consolidated e-Lekha '+' expand
  const fetchElekhaGroupTxns = useCallback(async (month, ho, division, hoa) => {
    const cacheKey = `group_${month}_${ho}_${division}_${hoa}`;
    if (elekhaTxnCache[cacheKey]?.loaded || elekhaTxnCache[cacheKey]?.loading) return;

    setElekhaTxnCache(prev => ({
      ...prev,
      [cacheKey]: { loading: true, loaded: false, rows: [], error: null }
    }));

    try {
      const { data, error: rpcErr } = await supabase.rpc('get_elekha_txns_for_group', {
        p_month: month,
        p_ho: ho,
        p_division: division,
        p_hoa: hoa,
        p_limit: 200
      });
      if (rpcErr) throw rpcErr;
      setElekhaTxnCache(prev => ({
        ...prev,
        [cacheKey]: { loading: false, loaded: true, rows: data || [], error: null }
      }));
    } catch (err) {
      console.error('Error fetching group transactions:', err);
      setElekhaTxnCache(prev => ({
        ...prev,
        [cacheKey]: { loading: false, loaded: false, rows: [], error: err.message || 'Failed to load transactions' }
      }));
    }
  }, [elekhaTxnCache]);

  const fetchUsers = useCallback(async () => {
    try {
      const { data, error } = await supabase
        .from('users')
        .select('*')
        .order('created_at', { ascending: true });
      if (error) throw error;
      setUsersList(data || []);
    } catch (err) {
      console.error('Error fetching users:', err);
    }
  }, []);

  useEffect(() => {
    if (isLoggedIn && currentUser && currentUser.type === 'SA') {
      fetchUsers();
    }
  }, [isLoggedIn, currentUser, fetchUsers]);

  // Build index lookup map for DDO Codes
  const ddoLookupMap = useMemo(() => {
    const map = {};
    ddoMappingList.forEach(item => {
      const code = String(item['DDO Code'] || '').trim();
      if (code) {
        map[code] = {
          ho: item.HO,
          division: item.Division,
          region: item.Region
        };
      }
    });
    return map;
  }, [ddoMappingList]);

  // Helper lookup maps and helpers for allowed offices and rights
  const officeNameToIdMap = useMemo(() => {
    const map = {};
    officeMapping.forEach(m => {
      const name = String(m['Office Name'] || '').trim().toLowerCase();
      const id = String(m['Office ID'] || '').trim();
      if (name && id) {
        map[name] = id;
      }
    });
    return map;
  }, [officeMapping]);

  const isOfficeAllowed = useCallback((officeId, officeName) => {
    if (!currentUser) return false;
    if (!currentUser.offices || currentUser.offices.length === 0) {
      return true;
    }
    if (officeId && currentUser.offices.includes(String(officeId))) {
      return true;
    }
    if (officeName) {
      const mappedId = officeNameToIdMap[String(officeName).trim().toLowerCase()];
      if (mappedId && currentUser.offices.includes(String(mappedId))) {
        return true;
      }
    }
    return false;
  }, [currentUser, officeNameToIdMap]);

  const getOfficeIdForElekhaRow = useCallback((row) => {
    const hoName = row.VR_HO || row.HO;
    if (!hoName) return null;
    return officeNameToIdMap[hoName.trim().toLowerCase()] || null;
  }, [officeNameToIdMap]);

  const hasRight = useCallback((tabKey) => {
    if (!currentUser) return false;
    if ((tabKey === 'users' || tabKey === 'sync') && currentUser.type !== 'SA') {
      return false;
    }
    if (!currentUser.rights || currentUser.rights.length === 0) {
      return true;
    }
    return currentUser.rights.includes(tabKey);
  }, [currentUser]);

  useEffect(() => {
    if (isLoggedIn && currentUser) {
      const allowedTabs = ['budget', 'elekha', 'revenue', 'users', 'sync'].filter(tab => hasRight(tab));
      if (allowedTabs.length > 0 && !allowedTabs.includes(activeTab)) {
        setActiveTab(allowedTabs[0]);
      }
    }
  }, [isLoggedIn, currentUser, activeTab, hasRight]);

  // Build lookup index map for e-Lekha Budget Summary (~1,471 consolidated HO+HOA rows)
  const elekhaLookupMap = useMemo(() => {
    const map = {};
    const len = elekhaBudgetSummary.length;
    for (let i = 0; i < len; i++) {
      const row = elekhaBudgetSummary[i];
      if (!row.hoa_lower || !row.ho_lower) continue;
      const key = `${row.ho_lower}_${row.hoa_lower}`;
      const payVal = Number(row.total_payment || 0) + Number(row.total_receipt || 0);
      if (!map[key]) {
        map[key] = {
          total: 0,
          txnCount: 0,
          ho: row.ho,
          hoa: row.hoa,
          region: row.region,
          description: row.description
        };
      }
      map[key].total += payVal;
      map[key].txnCount += Number(row.txn_count || 0);
    }
    return map;
  }, [elekhaBudgetSummary]);

  // Helper for cascading filters on Consolidated e-Lekha (Month + HO + Division + HOA)
  const getFilteredElekhaDataForColumn = useCallback((excludeColumnName) => {
    return elekhaConsolidatedData.filter(row => {
      // 0. Allowed Office check
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        const rowOfficeId = getOfficeIdForElekhaRow(row);
        if (!isOfficeAllowed(rowOfficeId, row.HO)) {
          return false;
        }
      }

      // 1. Column filters (checks for selected values, excluding the active column)
      for (const [colName, selectedSet] of Object.entries(elekhaColumnFilters)) {
        if (colName === excludeColumnName) continue;
        if (selectedSet && selectedSet.size > 0) {
          let val = '';
          if (colName === 'totalReceipt' || colName === 'totalPayment' || colName === 'netDiff' || colName === 'txnCount') {
            val = String(row[colName] ?? 0);
          } else {
            val = (row[colName] === undefined || row[colName] === null) ? '' : String(row[colName]).trim();
          }
          if (!selectedSet.has(val)) {
            return false;
          }
        }
      }

      // 2. Region Filter
      if (filterRegion !== 'All' && row.Region !== filterRegion) {
        return false;
      }
      // 3. DDO Code Filter
      if (filterDdoCode.trim() !== '') {
        if (!String(row['DDO Code'] || '').includes(filterDdoCode.trim())) return false;
      }
      // 4. HOA Filter
      if (filterHoa.trim() !== '') {
        if (!String(row.HOA || '').includes(filterHoa.trim())) return false;
      }
      // 5. Global Search
      if (elekhaSearch.trim() !== '') {
        const search = elekhaSearch.toLowerCase();
        const monthMatch = String(row.Month || '').toLowerCase().includes(search);
        const regMatch = String(row.Region || '').toLowerCase().includes(search);
        const ddoMatch = String(row['DDO Code'] || '').toLowerCase().includes(search);
        const hoMatch = String(row.HO || '').toLowerCase().includes(search);
        const divMatch = String(row.Division || '').toLowerCase().includes(search);
        const hoaMatch = String(row.HOA || '').toLowerCase().includes(search);
        const descMatch = String(row.Description || '').toLowerCase().includes(search);
        if (!monthMatch && !regMatch && !ddoMatch && !hoMatch && !divMatch && !hoaMatch && !descMatch) return false;
      }
      return true;
    });
  }, [elekhaConsolidatedData, currentUser, getOfficeIdForElekhaRow, isOfficeAllowed, elekhaColumnFilters, filterRegion, filterDdoCode, filterHoa, elekhaSearch]);

  // Consolidated e-Lekha filtered data (computed locally over ~2,817 summary rows)
  const filteredElekhaData = useMemo(() => {
    return getFilteredElekhaDataForColumn('');
  }, [getFilteredElekhaDataForColumn]);

  // Consolidated e-Lekha Paginated Data
  const paginatedElekhaData = useMemo(() => {
    const start = elekhaPage * elekhaRowsPerPage;
    return filteredElekhaData.slice(start, start + elekhaRowsPerPage);
  }, [filteredElekhaData, elekhaPage, elekhaRowsPerPage]);

  // Dropdown options for Detailed e-Lekha mode derived from consolidated summary (0 extra DB queries)
  const elekhaDetailFilterOptions = useMemo(() => {
    const months = new Set();
    const regions = new Set();
    const hos = new Set();
    const divisions = new Set();
    elekhaConsolidatedData.forEach(r => {
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        const rowOfficeId = getOfficeIdForElekhaRow(r);
        if (!isOfficeAllowed(rowOfficeId, r.HO)) return;
      }
      if (r.Month) months.add(r.Month);
      if (r.Region) regions.add(r.Region);
      if (r.HO) hos.add(r.HO);
      if (r.Division) divisions.add(r.Division);
    });
    const sortedMonths = getSortedUniqueMonths(Array.from(months).map(m => ({ Month: m })));
    return {
      months: sortedMonths,
      regions: Array.from(regions).sort(),
      hos: Array.from(hos).sort(),
      divisions: Array.from(divisions).sort()
    };
  }, [elekhaConsolidatedData, currentUser, getOfficeIdForElekhaRow, isOfficeAllowed]);

  // Budget filtered data (computed locally in React)
  // Mapped Budget Data containing calculated fields and virtual rows (pre-filter)
  const mappedBudgetData = useMemo(() => {
    const activeSchemeHoaSet = new Set();
    schemeHoaList.forEach(r => {
      const code = String(r['Scheme HOA'] || r['Scheme_HOA'] || r['scheme hoa'] || r['scheme_hoa'] || r['HOA'] || r['HOA Code'] || Object.values(r)[0] || '').trim();
      if (code && !isNaN(code)) {
        activeSchemeHoaSet.add(code);
      }
    });
    if (activeSchemeHoaSet.size === 0) {
      DEFAULT_SCHEME_HOAS.forEach(code => activeSchemeHoaSet.add(code));
    }

    // 1. Map existing budget rows and omit nil data (no allocation, no consumed, no e-lekha)
    const existingMappedRows = budgetData.map(row => {
      const unitName = String(row['Name of Unit (HO/Division)'] || '').trim();
      const hoa = String(row['HOA'] || '').trim();
      const key = `${unitName.toLowerCase()}_${hoa.toLowerCase()}`;
      const lookup = elekhaLookupMap[key];
      const eLekhaConsumedVal = lookup ? lookup.total : 0;
      const elekhaTxnCount = lookup ? (lookup.txnCount || 0) : 0;
      const hasElekhaTxns = elekhaTxnCount > 0;

      const aptAllotedVal = parseNumber(row['APT Alloted']);
      const aptConsumedVal = parseNumber(row['APT Consumed']);

      const diffVal = aptConsumedVal - eLekhaConsumedVal;
      const balanceVal = balanceType === 'elekha' ? (aptAllotedVal - eLekhaConsumedVal) : (aptAllotedVal - aptConsumedVal);
      const aptPctVal = aptAllotedVal > 0 ? (aptConsumedVal / aptAllotedVal) * 100 : 0;
      const elekhaPctVal = aptAllotedVal > 0 ? (eLekhaConsumedVal / aptAllotedVal) * 100 : 0;

      const isScheme = activeSchemeHoaSet.has(hoa) || Array.from(activeSchemeHoaSet).some(s => hoa.startsWith(s) || s.startsWith(hoa));
      const hasAnyData = aptAllotedVal !== 0 || aptConsumedVal !== 0 || eLekhaConsumedVal !== 0 || hasElekhaTxns;

      return {
        ...row,
        'APT Alloted': aptAllotedVal,
        'APT Consumed': aptConsumedVal,
        'e-lekha Consumed': eLekhaConsumedVal,
        'Diff. (APT - e-Lekha)': diffVal,
        'Balance': balanceVal,
        'APT Consumed %': aptPctVal,
        'e-Lekha Consumed %': elekhaPctVal,
        'isScheme': isScheme,
        'hasAnyData': hasAnyData,
        'elekhaTxnCount': elekhaTxnCount
      };
    }).filter(row => row.hasAnyData);

    // 2. Build map of existing keys
    const existingBudgetKeys = new Set(
      budgetData.map(row => `${String(row['Name of Unit (HO/Division)'] || '').trim().toLowerCase()}_${String(row['HOA'] || '').trim().toLowerCase()}`)
    );

    // 3. Find unique unit lookup info for Office ID and Region
    const unitToInfoMap = {};
    budgetData.forEach(row => {
      const uName = String(row['Name of Unit (HO/Division)'] || '').trim().toLowerCase();
      if (uName && !unitToInfoMap[uName]) {
        unitToInfoMap[uName] = {
          officeId: row['Office ID'] || '',
          region: row.Region || ''
        };
      }
    });

    // 4. Find virtual rows from consolidated e-Lekha summary (3201 / 5201 HOAs not in Budget table)
    const virtualRows = elekhaBudgetSummary
      .map(sRow => {
        const hoa = String(sRow.hoa || '').trim();
        if (!hoa.startsWith('3201') && !hoa.startsWith('5201')) return null;
        const ho = String(sRow.ho || '').trim();
        if (!ho) return null;

        const key = `${ho.toLowerCase()}_${hoa.toLowerCase()}`;
        if (existingBudgetKeys.has(key)) return null;

        const lookupInfo = unitToInfoMap[ho.toLowerCase()] || {};
        if (!lookupInfo.officeId || lookupInfo.officeId.trim() === '') {
          return null;
        }

        const payment = Number(sRow.total_payment || 0) + Number(sRow.total_receipt || 0);
        const txnCount = Number(sRow.txn_count || 0);
        if (payment === 0 && txnCount <= 0) return null;

        const vIsScheme = activeSchemeHoaSet.has(hoa) || Array.from(activeSchemeHoaSet).some(s => hoa.startsWith(s) || s.startsWith(hoa));

        return {
          'Office ID': lookupInfo.officeId,
          'Name of Unit (HO/Division)': ho,
          'Region': lookupInfo.region || sRow.region || '',
          'HOA': hoa,
          'Description': sRow.description || '',
          'APT Alloted': 0,
          'APT Consumed': 0,
          'e-lekha Consumed': payment,
          'Diff. (APT - e-Lekha)': 0 - payment,
          'Balance': balanceType === 'elekha' ? (0 - payment) : 0,
          'APT Consumed %': 0,
          'e-Lekha Consumed %': 0,
          'isScheme': vIsScheme,
          'hasAnyData': true,
          'elekhaTxnCount': txnCount
        };
      })
      .filter(Boolean);

    // 5. Combine existing mapped rows and virtual rows, sorted from A TO Z by Name of Unit (HO/Division)
    const combined = [...existingMappedRows, ...virtualRows];
    return combined.sort((a, b) => {
      const unitA = String(a['Name of Unit (HO/Division)'] || '').trim().toLowerCase();
      const unitB = String(b['Name of Unit (HO/Division)'] || '').trim().toLowerCase();
      const cmp = unitA.localeCompare(unitB, undefined, { sensitivity: 'base', numeric: true });
      if (cmp !== 0) return cmp;
      const hoaA = String(a['HOA'] || '').trim();
      const hoaB = String(b['HOA'] || '').trim();
      return hoaA.localeCompare(hoaB, undefined, { numeric: true });
    });
  }, [budgetData, elekhaLookupMap, elekhaBudgetSummary, schemeHoaList, balanceType]);

  // Helper to resolve Object Head for any budget row
  const getObjectHeadForRow = useCallback((row) => {
    if (!row) return null;
    const hoaStr = String(row.HOA || '').trim();
    const last2 = hoaStr.length >= 2 ? hoaStr.slice(-2) : '';
    const descStr = String(row.Description || '').trim();
    const descLower = descStr.toLowerCase();

    // 1. Direct match by last 2 digits from OBJECT_HEADS
    if (last2 && last2 !== '00') {
      const matched = OBJECT_HEADS.find(h => h.code === last2);
      if (matched) return matched;
    }

    // 2. Match by title or common aliases
    const matchedByTitle = OBJECT_HEADS.find(h => {
      const titleLower = h.title.toLowerCase();
      if (descLower.includes(titleLower)) return true;
      if (h.code === '08' && descLower.includes('ltc')) return true;
      if (h.code === '27' && descLower.includes('minor civil')) return true;
      if (h.code === '71' && (descLower.includes('ict') || descLower.includes('computerisation') || descLower.includes('modernisation of admin'))) return true;
      if (h.code === '01' && (descLower.includes('salaires') || descLower.includes('salary'))) return true;
      if ((h.code === '25' || h.code === '26') && (descLower.includes('advertising') || descLower.includes('advertisement'))) return true;
      return false;
    });
    if (matchedByTitle) return matchedByTitle;

    // 3. Fallback: if last2 is 2 digits and description has a sub-title after hyphen or underscore
    if (last2 && /^\d{2}$/.test(last2) && last2 !== '00') {
      let extractedTitle = '';
      if (descStr.includes('-')) {
        extractedTitle = descStr.split('-').pop().trim();
      } else if (descStr.includes('_')) {
        extractedTitle = descStr.split('_').pop().trim();
      }
      if (extractedTitle) {
        return { code: last2, title: extractedTitle };
      }
    }

    return null;
  }, []);

  // Helper for cascading filters on Budget
  const getFilteredDataForColumn = (excludeColumnName) => {
    return mappedBudgetData.filter(row => {
      // 0. Allowed Office check
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        if (!isOfficeAllowed(row['Office ID'], row['Name of Unit (HO/Division)'])) {
          return false;
        }
      }

      // 1. Search filter (searches by Name of Unit, Office ID, HOA, Description, Region)
      if (budgetSearch.trim() !== '') {
        const search = budgetSearch.toLowerCase();
        const unitMatch = String(row['Name of Unit (HO/Division)'] || '').toLowerCase().includes(search);
        const idMatch = String(row['Office ID'] || '').toLowerCase().includes(search);
        const hoaMatch = String(row.HOA || '').toLowerCase().includes(search);
        const descMatch = String(row.Description || '').toLowerCase().includes(search);
        const regionMatch = String(row.Region || '').toLowerCase().includes(search);
        if (!unitMatch && !idMatch && !hoaMatch && !descMatch && !regionMatch) return false;
      }

      // 2. Custom percentage search
      if (pctSearchVal.trim() !== '') {
        const targetPct = parseFloat(pctSearchVal);
        if (!isNaN(targetPct)) {
          const valToCompare = pctSearchType === 'apt' ? row['APT Consumed %'] : row['e-Lekha Consumed %'];
          if (valToCompare < targetPct) {
            return false;
          }
        }
      }

      // 3. Analysis filter (if active)
      if (isAnalysisMode && selectedAnalysisType !== 'all') {
        const aptAllotedVal = row['APT Alloted'];
        const aptConsumedVal = row['APT Consumed'];
        const elekhaConsumedVal = row['e-lekha Consumed'] || 0;

        if (selectedAnalysisType === 'over') {
          if (!(aptAllotedVal > 0 && aptConsumedVal > aptAllotedVal)) return false;
        } else if (selectedAnalysisType === 'under') {
          if (!(aptAllotedVal > 0 && (aptConsumedVal / aptAllotedVal) <= 0.20)) return false;
        } else if (selectedAnalysisType === 'no_allotment') {
          if (!(aptAllotedVal === 0 && elekhaConsumedVal > 0)) return false;
        }
      }

      // 4. Column filters (checks for selected values, excluding active column)
      for (const [colName, selectedSet] of Object.entries(budgetColumnFilters)) {
        if (colName === excludeColumnName) continue;
        if (selectedSet && selectedSet.size > 0) {
          let val = '';
          if (colName === 'APT Consumed %' || colName === 'e-Lekha Consumed %') {
            val = typeof row[colName] === 'number' ? row[colName].toFixed(2) : String(row[colName]);
          } else {
            val = (row[colName] === undefined || row[colName] === null) ? '' : String(row[colName]).trim();
          }
          if (!selectedSet.has(val)) {
            return false;
          }
        }
      }

      // 5. Scheme / Non-Scheme Fund filter
      if (fundFilter === 'scheme' && !row.isScheme) {
        return false;
      }
      if (fundFilter === 'non-scheme' && row.isScheme) {
        return false;
      }

      // 6. Object Head filter
      if (excludeColumnName !== 'Object Head' && budgetObjectHead !== 'All') {
        const head = getObjectHeadForRow(row);
        const hoaStr = String(row.HOA || '').trim();
        const matchesCode = hoaStr.endsWith(budgetObjectHead);
        const matchesHead = head && head.code === budgetObjectHead;
        if (!matchesCode && !matchesHead) {
          return false;
        }
      }

      return true;
    });
  };

  // Dynamic Object Heads present in the active table data (before Object Head filter is applied)
  const availableObjectHeads = useMemo(() => {
    const headsMap = new Map();
    const rows = getFilteredDataForColumn('Object Head');

    rows.forEach(row => {
      const head = getObjectHeadForRow(row);
      if (head && head.code && !headsMap.has(head.code)) {
        headsMap.set(head.code, head);
      }
    });

    if (headsMap.size === 0) {
      mappedBudgetData.forEach(row => {
        const head = getObjectHeadForRow(row);
        if (head && head.code && !headsMap.has(head.code)) {
          headsMap.set(head.code, head);
        }
      });
    }

    return Array.from(headsMap.values()).sort((a, b) => {
      const numA = parseInt(a.code, 10);
      const numB = parseInt(b.code, 10);
      if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
      return a.code.localeCompare(b.code);
    });
  }, [mappedBudgetData, budgetSearch, budgetColumnFilters, pctSearchVal, pctSearchType, isAnalysisMode, selectedAnalysisType, fundFilter, currentUser, isOfficeAllowed, getObjectHeadForRow]);

  // If active budgetObjectHead is not in the new available list, reset to 'All'
  useEffect(() => {
    if (budgetObjectHead !== 'All' && availableObjectHeads.length > 0) {
      const exists = availableObjectHeads.some(h => h.code === budgetObjectHead);
      if (!exists) {
        setBudgetObjectHead('All');
      }
    }
  }, [availableObjectHeads, budgetObjectHead]);

  // Budget filtered data (computed locally in React)
  const filteredBudgetData = useMemo(() => {
    return getFilteredDataForColumn('');
  }, [mappedBudgetData, budgetSearch, budgetColumnFilters, pctSearchVal, pctSearchType, isAnalysisMode, selectedAnalysisType, fundFilter, budgetObjectHead]);

  // Consolidated Budget Data grouped by Office (default view)
  const consolidatedBudgetData = useMemo(() => {
    const officeMap = {};
    filteredBudgetData.forEach(row => {
      const officeId = String(row['Office ID'] || '').trim();
      const unitName = String(row['Name of Unit (HO/Division)'] || '').trim();
      const key = `${officeId}||${unitName.toLowerCase()}`;
      if (!officeMap[key]) {
        officeMap[key] = {
          officeKey: key,
          'Office ID': officeId,
          'Name of Unit (HO/Division)': unitName,
          'Region': row['Region'] || '',
          'APT Alloted': 0,
          'APT Consumed': 0,
          'e-lekha Consumed': 0,
          'Diff. (APT - e-Lekha)': 0,
          'Balance': 0,
          hoaCount: 0,
          items: []
        };
      }
      const grp = officeMap[key];
      grp['APT Alloted'] += row['APT Alloted'] || 0;
      grp['APT Consumed'] += row['APT Consumed'] || 0;
      grp['e-lekha Consumed'] += row['e-lekha Consumed'] || 0;
      grp['Diff. (APT - e-Lekha)'] += row['Diff. (APT - e-Lekha)'] || 0;
      grp['Balance'] += row['Balance'] || 0;
      grp.hoaCount += 1;
      grp.items.push(row);
    });

    return Object.values(officeMap)
      .map(grp => ({
        ...grp,
        'APT Consumed %': grp['APT Alloted'] > 0 ? (grp['APT Consumed'] / grp['APT Alloted']) * 100 : 0,
        'e-Lekha Consumed %': grp['APT Alloted'] > 0 ? (grp['e-lekha Consumed'] / grp['APT Alloted']) * 100 : 0
      }))
      .sort((a, b) => {
        const uA = String(a['Name of Unit (HO/Division)'] || '').trim().toLowerCase();
        const uB = String(b['Name of Unit (HO/Division)'] || '').trim().toLowerCase();
        return uA.localeCompare(uB, undefined, { sensitivity: 'base', numeric: true });
      });
  }, [filteredBudgetData]);

  // Base filtered budget data before Scheme Only filter is applied
  const baseFilteredBudgetData = useMemo(() => {
    return mappedBudgetData.filter(row => {
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        if (!isOfficeAllowed(row['Office ID'], row['Name of Unit (HO/Division)'])) return false;
      }
      if (budgetSearch.trim() !== '') {
        const search = budgetSearch.toLowerCase();
        const unitMatch = String(row['Name of Unit (HO/Division)'] || '').toLowerCase().includes(search);
        const idMatch = String(row['Office ID'] || '').toLowerCase().includes(search);
        const hoaMatch = String(row.HOA || '').toLowerCase().includes(search);
        const descMatch = String(row.Description || '').toLowerCase().includes(search);
        const regionMatch = String(row.Region || '').toLowerCase().includes(search);
        if (!unitMatch && !idMatch && !hoaMatch && !descMatch && !regionMatch) return false;
      }
      if (budgetObjectHead !== 'All') {
        const head = getObjectHeadForRow(row);
        const hoaStr = String(row.HOA || '').trim();
        const matchesCode = hoaStr.endsWith(budgetObjectHead);
        const matchesHead = head && head.code === budgetObjectHead;
        if (!matchesCode && !matchesHead) return false;
      }
      return true;
    });
  }, [mappedBudgetData, currentUser, isOfficeAllowed, budgetSearch, budgetObjectHead, getObjectHeadForRow]);

  // Scheme Fund and Non-Scheme Fund KPI summary (single line)
  const schemeFundKpis = useMemo(() => {
    let schemeAllotted = 0;
    let schemeConsumedAPT = 0;
    let schemeConsumedElekha = 0;

    let nonSchemeAllotted = 0;
    let nonSchemeConsumedAPT = 0;
    let nonSchemeConsumedElekha = 0;

    baseFilteredBudgetData.forEach(row => {
      const alloted = parseNumber(row['APT Alloted']);
      const consumedAPT = parseNumber(row['APT Consumed']);
      const consumedElekha = row['e-lekha Consumed'] || 0;

      if (row.isScheme) {
        schemeAllotted += alloted;
        schemeConsumedAPT += consumedAPT;
        schemeConsumedElekha += consumedElekha;
      } else {
        nonSchemeAllotted += alloted;
        nonSchemeConsumedAPT += consumedAPT;
        nonSchemeConsumedElekha += consumedElekha;
      }
    });

    const schemeConsumed = schemeConsumedSource === 'elekha' ? schemeConsumedElekha : schemeConsumedAPT;
    const schemePct = schemeAllotted > 0 ? (schemeConsumed / schemeAllotted) * 100 : 0;

    const nonSchemeConsumed = schemeConsumedSource === 'elekha' ? nonSchemeConsumedElekha : nonSchemeConsumedAPT;
    const nonSchemePct = nonSchemeAllotted > 0 ? (nonSchemeConsumed / nonSchemeAllotted) * 100 : 0;

    return {
      schemeAllotted,
      schemeConsumedAPT,
      schemeConsumedElekha,
      schemeConsumed,
      schemePct,
      nonSchemeAllotted,
      nonSchemeConsumedAPT,
      nonSchemeConsumedElekha,
      nonSchemeConsumed,
      nonSchemePct
    };
  }, [baseFilteredBudgetData, schemeConsumedSource]);

  // Budget Paginated Data (switches between Consolidated Office rows & Detailed HOA rows)
  const activeBudgetRows = budgetViewMode === 'consolidated' ? consolidatedBudgetData : filteredBudgetData;

  const paginatedBudgetData = useMemo(() => {
    const start = budgetPage * budgetRowsPerPage;
    return activeBudgetRows.slice(start, start + budgetRowsPerPage);
  }, [activeBudgetRows, budgetPage, budgetRowsPerPage]);

  // Extract report date for the Budget tab
  const budgetReportDate = useMemo(() => {
    const budgetDateObj = reportMetadata.find(m => m.key === 'Budget_report_date');
    if (budgetDateObj && budgetDateObj.value) return budgetDateObj.value;
    const elekhaDateObj = reportMetadata.find(m => m.key === 'e-Lekha_report_date');
    if (elekhaDateObj && elekhaDateObj.value) return elekhaDateObj.value;
    return '';
  }, [reportMetadata]);

  // Budget tab KPI metrics summary (the 6 stats)
  const budgetKpis = useMemo(() => {
    let allotted = 0;
    let consumedAPT = 0;
    let consumedElekha = 0;
    let diff = 0;

    filteredBudgetData.forEach(row => {
      allotted += parseNumber(row['APT Alloted']);
      consumedAPT += parseNumber(row['APT Consumed']);
      consumedElekha += row['e-lekha Consumed'] || 0;
      diff += row['Diff. (APT - e-Lekha)'] || 0;
    });

    const aptUtil = allotted > 0 ? (consumedAPT / allotted) * 100 : 0;
    const elekhaUtil = allotted > 0 ? (consumedElekha / allotted) * 100 : 0;
    const balance = allotted - (balanceType === 'elekha' ? consumedElekha : consumedAPT);

    return {
      allotted,
      consumedAPT,
      consumedElekha,
      diff,
      balance,
      aptUtil,
      elekhaUtil
    };
  }, [filteredBudgetData, balanceType]);

  // e-Lekha tab KPI metrics summary (switches cleanly between Consolidated & Detailed server-side KPIs)
  const elekhaKpis = useMemo(() => {
    if (elekhaViewMode === 'detailed') {
      const totalReceipts = elekhaDetailedKpis.totalReceipts || 0;
      const totalPayments = elekhaDetailedKpis.totalPayments || 0;
      return {
        totalReceipts,
        totalPayments,
        diff: totalReceipts - totalPayments,
        numHoas: elekhaFilterOptionsFallback(elekhaConsolidatedData, 'HOA', elekhaDetailHo, elekhaDetailDivision, filterRegion),
        numHos: elekhaDetailHo !== 'All' ? 1 : elekhaDetailFilterOptions.hos.length,
        numDivs: elekhaDetailDivision !== 'All' ? 1 : elekhaDetailFilterOptions.divisions.length
      };
    }

    let totalReceipts = 0;
    let totalPayments = 0;
    const uniqueHoasFiltered = new Set();
    const uniqueHosFiltered = new Set();
    const uniqueDivsFiltered = new Set();

    filteredElekhaData.forEach(row => {
      totalReceipts += Number(row.totalReceipt || 0);
      totalPayments += Number(row.totalPayment || 0);
      if (row.HOA) uniqueHoasFiltered.add(String(row.HOA).trim());
      if (row.HO) uniqueHosFiltered.add(String(row.HO).trim());
      if (row.Division) uniqueDivsFiltered.add(String(row.Division).trim());
    });

    const diff = totalReceipts - totalPayments;

    return {
      totalReceipts,
      totalPayments,
      diff,
      numHoas: uniqueHoasFiltered.size,
      numHos: uniqueHosFiltered.size,
      numDivs: uniqueDivsFiltered.size
    };
  }, [elekhaViewMode, elekhaDetailedKpis, filteredElekhaData, elekhaConsolidatedData, elekhaDetailHo, elekhaDetailDivision, filterRegion, elekhaDetailFilterOptions]);

  function elekhaFilterOptionsFallback(rows, field, hoFilter, divFilter, regFilter) {
    const s = new Set();
    rows.forEach(r => {
      if (regFilter && regFilter !== 'All' && r.Region !== regFilter) return;
      if (hoFilter && hoFilter !== 'All' && r.HO !== hoFilter) return;
      if (divFilter && divFilter !== 'All' && r.Division !== divFilter) return;
      if (r[field]) s.add(String(r[field]).trim());
    });
    return s.size;
  }

  // Dynamic Statistics derived from active dataset
  const datasetStats = useMemo(() => {
    const sourceRows = elekhaData.length > 0 ? elekhaData : elekhaConsolidatedData;
    if (sourceRows.length === 0) return { rows: 0, hoas: 0, hos: 0, divisions: 0, regions: 0 };
    const hoas = new Set();
    const hos = new Set();
    const divisions = new Set();
    const regions = new Set();

    sourceRows.forEach(row => {
      if (row.HOA) hoas.add(String(row.HOA).trim());
      if (row.HO) hos.add(String(row.HO).trim());
      if (row.Division) divisions.add(String(row.Division).trim());
      if (row.Region) regions.add(String(row.Region).trim());
    });

    return {
      rows: sourceRows.length,
      hoas: hoas.size,
      hos: hos.size,
      divisions: divisions.size,
      regions: regions.size
    };
  }, [elekhaData, elekhaConsolidatedData]);

  // Analysis Statistics
  const analysisStats = useMemo(() => {
    let overCount = 0, overAllotted = 0, overConsumed = 0;
    let underCount = 0, underAllotted = 0, underConsumed = 0;
    let noAllotCount = 0, noAllotConsumed = 0;

    mappedBudgetData.forEach(row => {
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        if (!isOfficeAllowed(row['Office ID'], row['Name of Unit (HO/Division)'])) return;
      }
      if (budgetSearch.trim() !== '') {
        const search = budgetSearch.toLowerCase();
        const unitMatch = String(row['Name of Unit (HO/Division)'] || '').toLowerCase().includes(search);
        const idMatch = String(row['Office ID'] || '').toLowerCase().includes(search);
        const hoaMatch = String(row.HOA || '').toLowerCase().includes(search);
        const descMatch = String(row.Description || '').toLowerCase().includes(search);
        const regionMatch = String(row.Region || '').toLowerCase().includes(search);
        if (!unitMatch && !idMatch && !hoaMatch && !descMatch && !regionMatch) return;
      }

      const aptAllotedVal = row['APT Alloted'];
      const aptConsumedVal = row['APT Consumed'];
      const elekhaConsumedVal = row['e-lekha Consumed'] || 0;

      if (aptAllotedVal > 0 && aptConsumedVal > aptAllotedVal) {
        overCount++;
        overAllotted += aptAllotedVal;
        overConsumed += aptConsumedVal;
      }

      if (aptAllotedVal > 0 && (aptConsumedVal / aptAllotedVal) <= 0.20) {
        underCount++;
        underAllotted += aptAllotedVal;
        underConsumed += aptConsumedVal;
      }

      if (aptAllotedVal === 0 && elekhaConsumedVal > 0) {
        noAllotCount++;
        noAllotConsumed += elekhaConsumedVal;
      }
    });

    return {
      overCount, overAllotted, overConsumed,
      underCount, underAllotted, underConsumed,
      noAllotCount, noAllotConsumed
    };
  }, [mappedBudgetData, currentUser, isOfficeAllowed, budgetSearch]);

  // Aggregated Budget Chart Data
  const budgetChartData = useMemo(() => {
    if (selectedChartGroupBy === 'region') {
      const regionData = {};
      filteredBudgetData.forEach(row => {
        const reg = row.Region || 'Unknown';
        if (!regionData[reg]) regionData[reg] = { allotted: 0, consumed: 0, elekha: 0 };
        regionData[reg].allotted += row['APT Alloted'] || 0;
        regionData[reg].consumed += row['APT Consumed'] || 0;
        regionData[reg].elekha += row['e-lekha Consumed'] || 0;
      });

      return Object.entries(regionData).map(([reg, vals]) => ({
        label: reg,
        value: selectedChartMetric === 'alloted' ? vals.allotted : selectedChartMetric === 'consumed' ? vals.consumed : vals.elekha,
        value2: selectedChartMetric === 'consumed' ? vals.allotted : undefined
      }));
    }

    if (selectedChartGroupBy === 'status') {
      let safe = 0, warning = 0, over = 0;
      filteredBudgetData.forEach(row => {
        const pct = row['APT Consumed %'] || 0;
        if (pct > 100) over++;
        else if (pct >= 85) warning++;
        else safe++;
      });
      return [
        { label: 'Safe (< 85%)', value: safe },
        { label: 'Warning (85%-100%)', value: warning },
        { label: 'Over (> 100%)', value: over }
      ];
    }

    if (selectedChartGroupBy === 'hoa') {
      const hoaData = {};
      filteredBudgetData.forEach(row => {
        const hoa = row.HOA || 'Unknown';
        if (!hoaData[hoa]) hoaData[hoa] = { allotted: 0, consumed: 0, elekha: 0 };
        hoaData[hoa].allotted += row['APT Alloted'] || 0;
        hoaData[hoa].consumed += row['APT Consumed'] || 0;
        hoaData[hoa].elekha += row['e-lekha Consumed'] || 0;
      });

      return Object.entries(hoaData)
        .map(([hoa, vals]) => ({
          label: hoa,
          value: selectedChartMetric === 'alloted' ? vals.allotted : selectedChartMetric === 'consumed' ? vals.consumed : vals.elekha,
          value2: selectedChartMetric === 'consumed' ? vals.allotted : undefined
        }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 10);
    }

    return [];
  }, [filteredBudgetData, selectedChartGroupBy, selectedChartMetric]);

  // Compute the Matrix Data structure for the Vertical Revenue Report Comparison
  const verticalRevenueReportData = useMemo(() => {
    if (!generatedConfig || elekhaData.length === 0 || hoaList.length === 0) return null;

    const {
      type: gType,
      p1From: gP1From,
      p1To: gP1To,
      p2From: gP2From,
      p2To: gP2To,
      p1FromDate: gP1FromDate,
      p1ToDate: gP1ToDate,
      p2FromDate: gP2FromDate,
      p2ToDate: gP2ToDate,
      reportType: gReportType,
      groupBy: gGroupBy
    } = generatedConfig;

    const isInPeriod = (row, periodNum) => {
      if (gType === 'Month') {
        const rowMonth = row.Month;
        if (!rowMonth) return false;

        const start = periodNum === 1 ? gP1From : gP2From;
        const end = periodNum === 1 ? gP1To : gP2To;

        const startIdx = uniqueMonths.indexOf(start);
        const endIdx = uniqueMonths.indexOf(end);
        const rowIdx = uniqueMonths.indexOf(rowMonth);

        if (startIdx === -1 || endIdx === -1 || rowIdx === -1) return false;
        const min = Math.min(startIdx, endIdx);
        const max = Math.max(startIdx, endIdx);

        return rowIdx >= min && rowIdx <= max;
      } else {
        const txnDateStr = row['Txn Date'];
        if (!txnDateStr) return false;

        const parts = txnDateStr.split('-');
        if (parts.length !== 3) return false;
        const txnDate = `${parts[2]}-${parts[1]}-${parts[0]}`;

        const start = periodNum === 1 ? gP1FromDate : gP2FromDate;
        const end = periodNum === 1 ? gP1ToDate : gP2ToDate;

        return txnDate >= start && txnDate <= end;
      }
    };

    // Extract unique units for columns and map them to DDO codes using revenue_ddo_mapping
    const unitsSet = new Set();
    const divisionToDdosMap = {};

    // Build values index map: "HOA_UnitName_Period" -> sum
    const valMap = {}; // key: "HOA_UnitName_Period" -> sum

    const len = elekhaData.length;
    for (let i = 0; i < len; i++) {
      const row = elekhaData[i];
      const hoa = String(row.MappedHOA || row.HOA || '').trim();
      const cleanDdoCode = row.VR_DDO || String(row['DDO Code'] || '').trim().split('.')[0];

      if (!hoa) continue;

      // DDO Code / HO / Division / Region strictly from "Revenue DDO Mapping"
      const hoVal = row.VR_HO;
      const divisionVal = row.VR_Division;
      const regionVal = row.VR_Region;

      // Allowed Office filter
      if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
        const rowOfficeId = getOfficeIdForElekhaRow(row);
        if (!isOfficeAllowed(rowOfficeId, hoVal)) {
          continue;
        }
      }

      // Define column group label based on selection
      let groupVal = '';
      if (gGroupBy === 'ho') {
        groupVal = hoVal;
      } else if (gGroupBy === 'division') {
        groupVal = divisionVal; // group purely by division name!
        if (divisionVal && cleanDdoCode) {
          if (!divisionToDdosMap[divisionVal]) {
            divisionToDdosMap[divisionVal] = new Set();
          }
          divisionToDdosMap[divisionVal].add(cleanDdoCode);
        }
      } else {
        groupVal = regionVal;
      }

      if (!groupVal || groupVal.trim() === '') continue;
      unitsSet.add(groupVal);

      // Check receipts or payments value
      let valStr = '';
      if (hoa === '3201031010801' || hoa === '3201031010901') {
        valStr = row['Payment (Rs.)'];
      } else {
        valStr = row['Receipt (Rs.)'];
      }

      if (!valStr || valStr === '-') continue;
      let valAmount = parseFloat(valStr.replace(/,/g, '').trim());
      if (isNaN(valAmount)) continue;

      // Apply 4% for PLI and 12% for RPLI categories
      if (hoa.startsWith('801401')) {
        valAmount = valAmount * 0.04;
      } else if (hoa.startsWith('801402')) {
        valAmount = valAmount * 0.12;
      }

      const inP1 = isInPeriod(row, 1);
      const inP2 = isInPeriod(row, 2);

      if (inP1) {
        const key = `${hoa}_${groupVal}_1`;
        valMap[key] = (valMap[key] || 0) + valAmount;
      }
      if (inP2) {
        const key = `${hoa}_${groupVal}_2`;
        valMap[key] = (valMap[key] || 0) + valAmount;
      }
    }

    const uniqueUnitsSorted = Array.from(unitsSet).sort().map(name => {
      let label = name;
      if (gGroupBy === 'division' && divisionToDdosMap[name]) {
        const ddosStr = Array.from(divisionToDdosMap[name]).sort().join(', ');
        label = `${name} (${ddosStr})`;
      }
      return {
        name,
        label
      };
    });

    const allRawUnits = uniqueUnitsSorted.map(u => u.name);
    const selectedUnits = revenueColumnFilters['Unit'];
    const filteredUnits = uniqueUnitsSorted.filter(u => {
      if (selectedUnits && selectedUnits.size > 0) {
        return selectedUnits.has(u.name);
      }
      return true;
    });

    // Group rows by HOA Category
    const categoriesOrder = ['CCS', 'FS', 'IRGB', 'MO', 'Parcel', 'PLI', 'PLI Direct Cost', 'RPLI', 'RPLI Direct Cost'].filter(cat => {
      const selectedCats = revenueColumnFilters['Category'];
      if (selectedCats && selectedCats.size > 0) {
        return selectedCats.has(cat);
      }
      return true;
    });

    const groupedHoas = {};
    categoriesOrder.forEach(c => { groupedHoas[c] = []; });

    hoaList.forEach(item => {
      const cat = item.Category || 'Other';
      if (!categoriesOrder.includes(cat)) return;

      const hoaCode = String(item['HOA Code'] || '').trim();
      const desc = String(item.Description || '').trim();

      const selectedHoas = revenueColumnFilters['HOA'];
      if (selectedHoas && selectedHoas.size > 0) {
        if (!selectedHoas.has(hoaCode)) return;
      }

      const selectedDescs = revenueColumnFilters['Description'];
      if (selectedDescs && selectedDescs.size > 0) {
        if (!selectedDescs.has(desc)) return;
      }

      groupedHoas[cat].push(item);
    });

    // Sort HOA rows numerically within each category
    categoriesOrder.forEach(c => {
      groupedHoas[c].sort((a, b) => String(a['HOA Code']).localeCompare(String(b['HOA Code'])));
    });

    // Pre-calculate sums for cells & category subtotals
    const p1Totals = {}; // "HOA_UnitName" -> sum
    const p2Totals = {}; // "HOA_UnitName" -> sum
    const p1CatTotals = {}; // "Category_UnitName" -> sum
    const p2CatTotals = {}; // "Category_UnitName" -> sum

    categoriesOrder.forEach(cat => {
      const hoas = groupedHoas[cat] || [];
      hoas.forEach(hoa => {
        const hoaCode = String(hoa['HOA Code'] || '').trim();
        filteredUnits.forEach(g => {
          const valP1 = valMap[`${hoaCode}_${g.name}_1`] || 0;
          const valP2 = valMap[`${hoaCode}_${g.name}_2`] || 0;

          p1Totals[`${hoaCode}_${g.name}`] = valP1;
          p2Totals[`${hoaCode}_${g.name}`] = valP2;

          p1CatTotals[`${cat}_${g.name}`] = (p1CatTotals[`${cat}_${g.name}`] || 0) + valP1;
          p2CatTotals[`${cat}_${g.name}`] = (p2CatTotals[`${cat}_${g.name}`] || 0) + valP2;
        });
      });
    });

    // Pre-calculate Row & Column Gross Totals
    const rowP1Gross = {};
    const rowP2Gross = {};
    const catP1Gross = {};
    const catP2Gross = {};
    let grandP1Gross = 0;
    let grandP2Gross = 0;

    categoriesOrder.forEach(cat => {
      catP1Gross[cat] = 0;
      catP2Gross[cat] = 0;
      const hoas = groupedHoas[cat] || [];
      hoas.forEach(hoa => {
        const hoaCode = String(hoa['HOA Code'] || '').trim();
        let r1 = 0;
        let r2 = 0;
        filteredUnits.forEach(g => {
          r1 += p1Totals[`${hoaCode}_${g.name}`] || 0;
          r2 += p2Totals[`${hoaCode}_${g.name}`] || 0;
        });
        rowP1Gross[hoaCode] = r1;
        rowP2Gross[hoaCode] = r2;

        catP1Gross[cat] += r1;
        catP2Gross[cat] += r2;
      });
      grandP1Gross += catP1Gross[cat];
      grandP2Gross += catP2Gross[cat];
    });

    const unitP1Gross = {};
    const unitP2Gross = {};
    filteredUnits.forEach(g => {
      let u1 = 0;
      let u2 = 0;
      categoriesOrder.forEach(cat => {
        u1 += p1CatTotals[`${cat}_${g.name}`] || 0;
        u2 += p2CatTotals[`${cat}_${g.name}`] || 0;
      });
      unitP1Gross[g.name] = u1;
      unitP2Gross[g.name] = u2;
    });

    return {
      uniqueUnits: filteredUnits,
      allRawUnits,
      categoriesOrder,
      groupedHoas,
      p1Totals,
      p2Totals,
      p1CatTotals,
      p2CatTotals,
      rowP1Gross,
      rowP2Gross,
      catP1Gross,
      catP2Gross,
      grandP1Gross,
      grandP2Gross,
      unitP1Gross,
      unitP2Gross
    };
  }, [generatedConfig, elekhaData, hoaList, uniqueMonths, ddoLookupMap, revenueColumnFilters, currentUser, isOfficeAllowed, getOfficeIdForElekhaRow]);

  // Category KPIs calculation for Vertical Revenue comparison tab
  const revenueKpis = useMemo(() => {
    if (!verticalRevenueReportData) return null;
    const { uniqueUnits } = verticalRevenueReportData;
    const result = {};

    const catsToCalc = ['CCS', 'FS', 'IRGB', 'MO', 'Parcel', 'PLI', 'PLI Direct Cost', 'RPLI', 'RPLI Direct Cost'];
    catsToCalc.forEach(cat => {
      let p1Sum = 0;
      let p2Sum = 0;
      uniqueUnits.forEach(g => {
        p1Sum += verticalRevenueReportData.p1CatTotals[`${cat}_${g.name}`] || 0;
        p2Sum += verticalRevenueReportData.p2CatTotals[`${cat}_${g.name}`] || 0;
      });
      result[cat] = { p1: p1Sum, p2: p2Sum };
    });

    const kpiResult = {
      CCS: result['CCS'] || { p1: 0, p2: 0 },
      FS: result['FS'] || { p1: 0, p2: 0 },
      IRGB: result['IRGB'] || { p1: 0, p2: 0 },
      MO: result['MO'] || { p1: 0, p2: 0 },
      Parcel: result['Parcel'] || { p1: 0, p2: 0 },
      PLI: {
        p1: (result['PLI']?.p1 || 0) + (result['PLI Direct Cost']?.p1 || 0),
        p2: (result['PLI']?.p2 || 0) + (result['PLI Direct Cost']?.p2 || 0)
      },
      RPLI: {
        p1: (result['RPLI']?.p1 || 0) + (result['RPLI Direct Cost']?.p1 || 0),
        p2: (result['RPLI']?.p2 || 0) + (result['RPLI Direct Cost']?.p2 || 0)
      }
    };

    let grossP1 = 0;
    let grossP2 = 0;
    catsToCalc.forEach(cat => {
      grossP1 += result[cat]?.p1 || 0;
      grossP2 += result[cat]?.p2 || 0;
    });
    kpiResult['Gross'] = { p1: grossP1, p2: grossP2 };

    return kpiResult;
  }, [verticalRevenueReportData]);

  // Aggregated Vertical Revenue Chart Data (excluding Gross)
  const revenueChartData = useMemo(() => {
    if (!revenueKpis) return [];
    const categories = ['CCS', 'FS', 'IRGB', 'MO', 'Parcel', 'PLI', 'RPLI'];
    return categories.map(cat => ({
      label: translateCategoryVal(cat),
      value: revenueKpis[cat]?.p1 || 0,
      value2: revenueKpis[cat]?.p2 || 0
    }));
  }, [revenueKpis]);

  // Period label helper method
  const getPeriodLabel = useCallback((periodNum) => {
    if (!generatedConfig) return periodNum === 1 ? 'P1' : 'P2';
    const { type, p1From, p1To, p2From, p2To, p1FromDate, p1ToDate, p2FromDate, p2ToDate } = generatedConfig;
    if (type === 'Month') {
      if (periodNum === 1) {
        return p1From === p1To ? p1From : `${p1From} to ${p1To}`;
      } else {
        return p2From === p2To ? p2From : `${p2From} to ${p2To}`;
      }
    } else {
      const formatNiceDate = (dStr) => {
        if (!dStr) return '';
        const parts = dStr.split('-');
        if (parts.length === 3) {
          return `${parts[2]}/${parts[1]}/${parts[0].substring(2)}`;
        }
        return dStr;
      };
      if (periodNum === 1) {
        return `${formatNiceDate(p1FromDate)} to ${formatNiceDate(p1ToDate)}`;
      } else {
        return `${formatNiceDate(p2FromDate)} to ${formatNiceDate(p2ToDate)}`;
      }
    }
  }, [generatedConfig]);


  // Authentication Handlers
  const handleLogin = async (e) => {
    e.preventDefault();
    setLoginError('');
    if (!loginUserId || !loginPassword) {
      setLoginError('User ID and Password are required.');
      return;
    }
    try {
      const { data, error } = await supabase
        .from('users')
        .select('*')
        .eq('user_id', loginUserId.trim())
        .single();

      if (error || !data) {
        setLoginError('Invalid User ID or password.');
        return;
      }

      if (data.password !== loginPassword) {
        setLoginError('Invalid User ID or password.');
        return;
      }

      // Successful login
      setCurrentUser(data);
      setIsLoggedIn(true);
      localStorage.setItem('cebar_user', JSON.stringify(data));
      setLoginUserId('');
      setLoginPassword('');
    } catch (err) {
      console.error('Login error:', err);
      setLoginError('An error occurred during login. Please try again.');
    }
  };

  const handleLogout = () => {
    setCurrentUser(null);
    setIsLoggedIn(false);
    localStorage.removeItem('cebar_user');
    setElekhaDetailedRows([]);
    setElekhaDetailedTotal(0);
    setSqlMigrationWarning('');
    setActiveTab('budget');
  };

  const handlePasswordChange = async (e) => {
    e.preventDefault();
    setPasswordChangeError('');
    if (!newPassword || !confirmNewPassword) {
      setPasswordChangeError('All fields are required.');
      return;
    }
    if (newPassword === 'Ahd@12345') {
      setPasswordChangeError('New password cannot be the default password.');
      return;
    }
    if (newPassword !== confirmNewPassword) {
      setPasswordChangeError('Passwords do not match.');
      return;
    }

    try {
      const { error } = await supabase
        .from('users')
        .update({ password: newPassword, needs_password_change: false })
        .eq('user_id', currentUser.user_id);

      if (error) throw error;

      // Update local state
      const updatedUser = { ...currentUser, password: newPassword, needs_password_change: false };
      setCurrentUser(updatedUser);
      localStorage.setItem('cebar_user', JSON.stringify(updatedUser));
      setNewPassword('');
      setConfirmNewPassword('');
    } catch (err) {
      console.error('Password change error:', err);
      setPasswordChangeError('Failed to change password. Please try again.');
    }
  };

  const handleVoluntaryPasswordChange = async (e) => {
    e.preventDefault();
    setVPasswordChangeError('');
    if (!vCurrentPassword || !vNewPassword || !vConfirmNewPassword) {
      setVPasswordChangeError('All fields are required.');
      return;
    }
    if (vCurrentPassword !== currentUser.password) {
      setVPasswordChangeError('Current password is incorrect.');
      return;
    }
    if (vNewPassword === 'Ahd@12345') {
      setVPasswordChangeError('New password cannot be the default password.');
      return;
    }
    if (vNewPassword !== vConfirmNewPassword) {
      setVPasswordChangeError('New passwords do not match.');
      return;
    }

    try {
      const { error } = await supabase
        .from('users')
        .update({ password: vNewPassword, needs_password_change: false })
        .eq('user_id', currentUser.user_id);

      if (error) throw error;

      // Update local state
      const updatedUser = { ...currentUser, password: vNewPassword, needs_password_change: false };
      setCurrentUser(updatedUser);
      localStorage.setItem('cebar_user', JSON.stringify(updatedUser));
      setVCurrentPassword('');
      setVNewPassword('');
      setVConfirmNewPassword('');
      setShowChangePasswordModal(false);
      alert('Password changed successfully.');
    } catch (err) {
      console.error('Password change error:', err);
      setVPasswordChangeError('Failed to change password. Please try again.');
    }
  };

  // User Management Handlers (SA only)
  const handleCreateOrUpdateUser = async (e) => {
    e.preventDefault();
    setUserManagementError('');

    if (!manageUserId || !manageName || !manageMobileNo) {
      setUserManagementError('All fields except office select are required.');
      return;
    }

    if (manageUserId.length !== 8 || !/^\d+$/.test(manageUserId)) {
      setUserManagementError('User ID must be exactly 8 digits.');
      return;
    }

    if (manageMobileNo.length !== 10 || !/^\d+$/.test(manageMobileNo)) {
      setUserManagementError('Mobile Number must be exactly 10 digits.');
      return;
    }

    let calculatedOfficeStr = 'All Offices';
    if (manageOffices.length === 1) {
      const found = officeMapping.find(o => String(o['Office ID']) === manageOffices[0]);
      calculatedOfficeStr = found ? found['Office Name'] : '1 Office';
    } else if (manageOffices.length > 0 && manageOffices.length < officeMapping.length) {
      calculatedOfficeStr = `${manageOffices.length} Offices`;
    }

    try {
      if (isEditingUser) {
        // Master user cannot have their type changed from SA
        if (manageUserId === '10032853' && manageType !== 'SA') {
          setUserManagementError('Master user must be of type SA.');
          return;
        }

        const { error } = await supabase
          .from('users')
          .update({
            name: manageName.trim(),
            mobile_no: manageMobileNo.trim(),
            office: calculatedOfficeStr,
            type: manageType,
            offices: manageOffices,
            rights: manageRights
          })
          .eq('user_id', manageUserId);

        if (error) throw error;

        // Update local session if editing self
        if (currentUser && currentUser.user_id === manageUserId) {
          const updatedUser = {
            ...currentUser,
            name: manageName.trim(),
            mobile_no: manageMobileNo.trim(),
            office: calculatedOfficeStr,
            type: manageType,
            offices: manageOffices,
            rights: manageRights
          };
          setCurrentUser(updatedUser);
          localStorage.setItem('cebar_user', JSON.stringify(updatedUser));
        }
      } else {
        // Check if user already exists
        const { data: existingUser } = await supabase
          .from('users')
          .select('user_id')
          .eq('user_id', manageUserId)
          .single();

        if (existingUser) {
          setUserManagementError('User ID already exists.');
          return;
        }

        const { error } = await supabase
          .from('users')
          .insert([{
            user_id: manageUserId,
            name: manageName.trim(),
            mobile_no: manageMobileNo.trim(),
            office: calculatedOfficeStr,
            type: manageType,
            password: 'Ahd@12345',
            needs_password_change: true,
            offices: manageOffices,
            rights: manageRights
          }]);

        if (error) throw error;
      }

      // Refresh list and close modal
      await fetchUsers();
      setShowUserModal(false);
      resetUserManagementForm();
    } catch (err) {
      console.error('User save error:', err);
      setUserManagementError('Failed to save user. Please try again.');
    }
  };

  const resetUserManagementForm = () => {
    setManageUserId('');
    setManageName('');
    setManageMobileNo('');
    setManageOffice('');
    setManageType('View');
    setIsEditingUser(false);
    setUserManagementError('');
    setManageOffices(officeMapping.map(o => String(o['Office ID'])));
    setManageRights(['budget', 'elekha', 'revenue', 'users', 'sync']);
    setOfficeSearchQuery('');
  };

  const handleEditClick = (user) => {
    setManageUserId(user.user_id);
    setManageName(user.name);
    setManageMobileNo(user.mobile_no);
    setManageOffice(user.office || '');
    setManageType(user.type);
    setIsEditingUser(true);
    setManageOffices(user.offices && user.offices.length > 0 ? user.offices : officeMapping.map(o => String(o['Office ID'])));
    setManageRights(user.rights && user.rights.length > 0 ? user.rights : ['budget', 'elekha', 'revenue', 'users', 'sync']);
    setOfficeSearchQuery('');
    setShowUserModal(true);
  };

  const handleDeleteUser = async (userId) => {
    if (userId === '10032853') {
      alert('Master user ID cannot be deleted.');
      return;
    }

    const userToDelete = usersList.find(u => u.user_id === userId);
    if (userToDelete?.type === 'SA' && currentUser.user_id !== '10032853') {
      alert('Only the master user 10032853 can delete SA users.');
      return;
    }

    if (!confirm(`Are you sure you want to delete user ${userId}?`)) {
      return;
    }

    try {
      const { error } = await supabase
        .from('users')
        .delete()
        .eq('user_id', userId);

      if (error) throw error;
      await fetchUsers();
    } catch (err) {
      console.error('Error deleting user:', err);
      alert('Failed to delete user. Please try again.');
    }
  };

  const handleResetUserPassword = async (userId) => {
    if (!confirm(`Are you sure you want to reset password for user ${userId} to default password (Ahd@12345)?`)) {
      return;
    }
    try {
      const { error } = await supabase
        .from('users')
        .update({ password: 'Ahd@12345', needs_password_change: true })
        .eq('user_id', userId);

      if (error) throw error;
      alert(`Password for user ${userId} reset successfully to Ahd@12345.`);
      await fetchUsers();
    } catch (err) {
      console.error('Error resetting password:', err);
      alert('Failed to reset password. Please try again.');
    }
  };

  // Database Synchronization Handlers (SA only)
  const handleFileChange = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    setSyncFile(file);
    setSyncError('');
    setSyncSuccess(false);
    setSyncProgress('Parsing file...');

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = evt.target.result;
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Parse rows to JSON
        const json = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

        if (json.length === 0) {
          throw new Error('The selected file is empty.');
        }

        // Get headers of first sheet
        const headersJson = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        const headers = headersJson[0] ? headersJson[0].map(h => String(h).trim()) : [];

        if (headers.length === 0) {
          throw new Error('No column headers detected in the file.');
        }

        setSyncHeaders(headers);
        setParsedRows(json);

        // Pre-build default mappings
        const targetCols = syncTable === 'Budget' ? BUDGET_COLUMNS : ELEKHA_COLUMNS;
        const initialMapping = {};

        targetCols.forEach(targetCol => {
          const normalizedTarget = targetCol.toLowerCase().replace(/[^a-z0-9]/g, '');

          const match = headers.find(h => {
            const normalizedHeader = h.toLowerCase().replace(/[^a-z0-9]/g, '');
            return normalizedHeader === normalizedTarget ||
              normalizedHeader.includes(normalizedTarget) ||
              normalizedTarget.includes(normalizedHeader);
          });

          initialMapping[targetCol] = match || '';
        });

        setColumnMapping(initialMapping);
        setSyncProgress(`Loaded file successfully. Found ${json.length} rows.`);
      } catch (err) {
        console.error('File parse error:', err);
        setSyncError(`Error reading file: ${err.message || err}`);
        setSyncFile(null);
        setSyncHeaders([]);
        setParsedRows([]);
        setColumnMapping({});
        setSyncProgress('');
      }
    };

    reader.onerror = () => {
      setSyncError('Error reading file.');
      setSyncFile(null);
      setSyncProgress('');
    };

    reader.readAsArrayBuffer(file);
  };

  const handleStartSync = async () => {
    if (!syncFile || parsedRows.length === 0) {
      setSyncError('Please upload a file first.');
      return;
    }

    const activeMapping = { ...columnMapping };
    const targetCols = syncTable === 'Budget' ? BUDGET_COLUMNS : ELEKHA_COLUMNS;

    const mappedCount = Object.values(activeMapping).filter(v => !!v).length;
    if (mappedCount === 0) {
      setSyncError('No columns are mapped. Please map at least one column to import data.');
      return;
    }

    if (!confirm(`Are you sure you want to save ${parsedRows.length} rows to the "${syncTable}" table in Supabase in ${syncMode.toUpperCase()} mode?`)) {
      return;
    }

    setIsSyncing(true);
    setSyncError('');
    setSyncSuccess(false);
    setSyncProgress('Preparing synchronization...');

    try {
      const dbTable = syncTable === 'Budget' ? 'Budget' : 'e-Lekha';

      // 1. If REPLACE mode is active, delete all records first
      if (syncMode === 'replace') {
        setSyncProgress('Deleting existing table records in Supabase...');
        const { error: deleteError } = await supabase
          .from(dbTable)
          .delete()
          .neq('id', -1);

        if (deleteError) {
          throw new Error(`Failed to clear table records: ${deleteError.message}`);
        }
      }

      // 2. Format parsed rows into DB schema objects
      setSyncProgress('Formatting records for database insertion...');
      const formattedRows = parsedRows.map(row => {
        const dbRecord = {};

        targetCols.forEach(col => {
          const fileColName = activeMapping[col];
          if (fileColName) {
            let val = row[fileColName];

            if (syncTable === 'Budget') {
              if (col === 'Year') {
                dbRecord[col] = val ? parseInt(String(val).replace(/\D/g, ''), 10) : null;
              } else if (col === 'HOA') {
                let hoaVal = '';
                if (val !== undefined && val !== null && val !== '') {
                  const num = Number(val);
                  if (!isNaN(num)) {
                    hoaVal = num.toFixed(0);
                  } else {
                    hoaVal = String(val).trim();
                  }
                }
                if (hoaVal && /^\d+$/.test(hoaVal)) {
                  hoaVal = hoaVal.padStart(15, '0');
                }
                dbRecord[col] = hoaVal;
              } else if ([
                'Allotted Budget (A)',
                'Reallotted Budget (B)',
                'Distributed Budget (C)',
                'Transferred Budget (D)',
                'Re-Appropritaion Receipt (E)',
                'Re-Appropritaion Transferred (F)',
                'Reserved Budget (G)',
                'Consumed Budget (H)',
                'Consumable Budget (I)',
                'Liability (J)'
              ].includes(col)) {
                dbRecord[col] = val ? parseFloat(String(val).replace(/[^0-9.-]/g, '')) : 0;
              } else {
                dbRecord[col] = val ? String(val).trim() : '';
              }
            } else {
              // e-Lekha formatting
              if (col === 'DDO Code' || col === 'TE Number') {
                dbRecord[col] = val ? parseInt(String(val).replace(/\D/g, ''), 10) : null;
              } else if (col === 'HOA') {
                let hoaVal = '';
                if (val !== undefined && val !== null && val !== '') {
                  const num = Number(val);
                  if (!isNaN(num)) {
                    hoaVal = num.toFixed(0);
                  } else {
                    hoaVal = String(val).trim();
                  }
                }
                if (hoaVal && /^\d+$/.test(hoaVal)) {
                  hoaVal = hoaVal.padStart(15, '0');
                }
                dbRecord[col] = hoaVal.substring(0, 15);
              } else if (col === 'Receipt (Rs.)' || col === 'Payment (Rs.)') {
                dbRecord[col] = val ? String(val).trim() : '0';
              } else {
                dbRecord[col] = val ? String(val).trim() : '';
              }
            }
          }
        });

        return dbRecord;
      });

      // 3. Batch upload the formatted records in chunks of 500
      const CHUNK_SIZE = 500;
      const totalChunks = Math.ceil(formattedRows.length / CHUNK_SIZE);

      for (let i = 0; i < totalChunks; i++) {
        const chunk = formattedRows.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        setSyncProgress(`Uploading batch ${i + 1} of ${totalChunks} (${chunk.length} rows)...`);

        const { error: insertError } = await supabase
          .from(dbTable)
          .insert(chunk);

        if (insertError) {
          throw new Error(`Failed to insert batch ${i + 1}: ${insertError.message}`);
        }
      }

      // 4. Save report date metadata to Supabase
      setSyncProgress('Saving report metadata...');
      const { error: metaError } = await supabase
        .from('report_metadata')
        .upsert({ key: dbTable + '_report_date', value: syncReportDate });

      if (metaError) {
        throw new Error(`Failed to save report date metadata: ${metaError.message}`);
      }

      // 5. Refresh materialized summary views when e-Lekha changes
      if (syncTable === 'e-Lekha') {
        setSyncProgress('Refreshing consolidated summary views...');
        const { error: refreshErr } = await supabase.rpc('refresh_elekha_summaries');
        if (refreshErr) {
          console.warn('Could not refresh materialized views automatically:', refreshErr);
        }
      }

      // Invalidate local session caches so tabs reload updated summaries
      setBudgetLoaded(false);
      setElekhaConsolidatedLoaded(false);
      setRevenueLoadedKey('');
      setElekhaTxnCache({});

      setSyncProgress('Upload complete! Finalizing synchronization...');
      setSyncSuccess(true);

      // Clear sync states
      setSyncFile(null);
      setSyncHeaders([]);
      setParsedRows([]);
      setColumnMapping({});
      setFileInputKey(Date.now());
    } catch (err) {
      console.error('Database Sync Error:', err);
      setSyncError(`Sync failed: ${err.message || err}`);
    } finally {
      setIsSyncing(false);
    }
  };

  // Click handler to re-calculate vertical revenue matrix
  const handleGenerate = () => {
    setGeneratedConfig({
      type: revenueType,
      p1From,
      p1To,
      p2From,
      p2To,
      p1FromDate,
      p1ToDate,
      p2FromDate,
      p2ToDate,
      reportType,
      groupBy
    });
  };

  // Close export dropdown on outside click
  useEffect(() => {
    if (!exportMenuOpen && !elekhaExportMenuOpen && !revenueExportMenuOpen) return;
    const close = () => {
      setExportMenuOpen(false);
      setElekhaExportMenuOpen(false);
      setRevenueExportMenuOpen(false);
    };
    document.addEventListener('click', close);
    return () => document.removeEventListener('click', close);
  }, [exportMenuOpen, elekhaExportMenuOpen, revenueExportMenuOpen]);

  // PDF Export for Budget Report (exports Consolidated Offices or Detailed HOA rows)
  const handleExportBudgetPDF = () => {
    const esc = (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const num = (v) => (typeof v === 'number' ? v.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : esc(v || '–'));
    const pct = (v) => (typeof v === 'number' ? v.toFixed(2) + '%' : esc(v || '0.00%'));
    const isConsol = budgetViewMode === 'consolidated';
    const sourceRows = isConsol ? consolidatedBudgetData : filteredBudgetData;
    const rowsHtml = sourceRows.map(r => `
      <tr>
        <td>${esc(r['Office ID'])}</td>
        <td>${esc(r['Name of Unit (HO/Division)'])}</td>
        <td>${esc(r['Region'])}</td>
        ${isConsol ? `<td class="n">${esc(r.hoaCount)}</td>` : `<td>${esc(r['HOA'])}</td><td>${esc(r['Description'])}</td>`}
        <td class="n">${num(r['APT Alloted'])}</td>
        <td class="n">${num(r['APT Consumed'])}</td>
        <td class="n">${num(r['e-lekha Consumed'])}</td>
        <td class="n">${num(r['Diff. (APT - e-Lekha)'])}</td>
        <td class="n">${num(r['Balance'])}</td>
        <td class="n">${pct(r['APT Consumed %'])}</td>
        <td class="n">${pct(r['e-Lekha Consumed %'])}</td>
      </tr>`).join('');
    const w = window.open('', '_blank');
    if (!w) { alert('Please allow pop-ups to export the PDF.'); return; }
    w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Office Budget Utilization Summary</title>
      <style>
        @page { size: A4 landscape; margin: 10mm; }
        body { font-family: Arial, sans-serif; color: #1e1b4b; }
        h1 { font-size: 16px; margin: 0 0 4px; color: #6d28d9; }
        p { font-size: 10px; margin: 0 0 10px; color: #475569; }
        table { width: 100%; border-collapse: collapse; font-size: 8.5px; }
        th { background: #6d28d9; color: #fff; padding: 5px 4px; text-align: left; }
        td { padding: 4px; border-bottom: 1px solid #e2e8f0; }
        td.n { text-align: right; white-space: nowrap; }
        tr:nth-child(even) td { background: #f5f3ff; }
      </style></head><body>
      <h1>Office Budget Utilization Summary (${isConsol ? 'Consolidated by Office' : 'Detailed'})</h1>
      <p>${sourceRows.length} records • Generated ${new Date().toLocaleString('en-IN')}</p>
      <table><thead><tr>
        <th>Office ID</th><th>Name of Unit</th><th>Region</th>${isConsol ? '<th>HOAs</th>' : '<th>HOA</th><th>Description</th>'}
        <th>APT Alloted</th><th>APT Consumed</th><th>e-Lekha Consumed</th><th>Diff.</th><th>Balance</th><th>APT %</th><th>e-Lekha %</th>
      </tr></thead><tbody>${rowsHtml}</tbody></table>
      <script>window.onload = function () { setTimeout(function () { window.print(); }, 300); };<\/script>
      </body></html>`);
    w.document.close();
  };

  // CSV Export for Budget Report
  const handleExportBudgetCSV = () => {
    const csvRows = [];
    const isConsol = budgetViewMode === 'consolidated';
    const sourceRows = isConsol ? consolidatedBudgetData : filteredBudgetData;
    const header = isConsol
      ? ['Office ID', 'Name of Unit (HO/Division)', 'Region', 'HOAs', 'APT Alloted', 'APT Consumed', 'e-lekha Consumed', 'Diff. (APT - e-Lekha)', 'Balance', 'APT Consumed %', 'e-Lekha Consumed %']
      : ['Office ID', 'Name of Unit (HO/Division)', 'Region', 'HOA', 'Description', 'APT Alloted', 'APT Consumed', 'e-lekha Consumed', 'Diff. (APT - e-Lekha)', 'Balance', 'APT Consumed %', 'e-Lekha Consumed %'];
    csvRows.push(header.map(h => `"${h.replace(/"/g, '""')}"`).join(','));

    sourceRows.forEach(row => {
      const line = isConsol
        ? [row['Office ID'], row['Name of Unit (HO/Division)'], row['Region'], row.hoaCount, row['APT Alloted'], row['APT Consumed'], row['e-lekha Consumed'], row['Diff. (APT - e-Lekha)'], row['Balance'], row['APT Consumed %'], row['e-Lekha Consumed %']]
        : [row['Office ID'], row['Name of Unit (HO/Division)'], row['Region'], row['HOA'], row['Description'], row['APT Alloted'], row['APT Consumed'], row['e-lekha Consumed'], row['Diff. (APT - e-Lekha)'], row['Balance'], row['APT Consumed %'], row['e-Lekha Consumed %']];
      csvRows.push(line.map(val => `"${String(val ?? '').replace(/"/g, '""')}"`).join(','));
    });

    const blob = new Blob([csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', isConsol ? 'Budget_Consolidated_Export.csv' : 'Budget_Detailed_Export.csv');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Excel Export for Budget Report
  const handleExportBudgetExcel = () => {
    const isConsol = budgetViewMode === 'consolidated';
    const sourceRows = isConsol ? consolidatedBudgetData : filteredBudgetData;
    const exportData = sourceRows.map(row => {
      const base = {
        'Office ID': row['Office ID'] || '–',
        'Name of Unit (HO/Division)': row['Name of Unit (HO/Division)'] || '–',
        'Region': row['Region'] || '–'
      };
      if (isConsol) {
        base['No. of HOAs'] = row.hoaCount ?? 0;
      } else {
        base['HOA'] = row['HOA'] || '–';
        base['Description'] = row['Description'] || '–';
      }
      base['APT Alloted'] = row['APT Alloted'] ?? 0;
      base['APT Consumed'] = row['APT Consumed'] ?? 0;
      base['e-Lekha Consumed'] = row['e-lekha Consumed'] ?? 0;
      base['Diff. (APT - e-Lekha)'] = row['Diff. (APT - e-Lekha)'] ?? 0;
      base['Balance'] = row['Balance'] ?? 0;
      base['APT Consumed %'] = typeof row['APT Consumed %'] === 'number' ? (row['APT Consumed %'].toFixed(2) + '%') : (row['APT Consumed %'] || '0.00%');
      base['e-Lekha Consumed %'] = typeof row['e-Lekha Consumed %'] === 'number' ? (row['e-Lekha Consumed %'].toFixed(2) + '%') : (row['e-Lekha Consumed %'] || '0.00%');
      return base;
    });

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, isConsol ? 'Budget Consolidated' : 'Budget Report');
    XLSX.writeFile(workbook, isConsol ? 'Budget_Consolidated_Export.xlsx' : 'Budget_Detailed_Export.xlsx');
  };

  // Helper to fetch matching detailed e-Lekha rows on-demand only when exporting in Detailed mode
  const fetchAllDetailedElekhaForExport = async (maxRows = 10000) => {
    let allowedHos = null;
    if (currentUser && currentUser.offices && currentUser.offices.length > 0) {
      const hoNames = new Set();
      officeMapping.forEach(m => {
        const id = String(m['Office ID'] || m['office_id'] || '').trim();
        const name = String(m['Office Name'] || m['office_name'] || '').trim().toLowerCase();
        if (id && name && currentUser.offices.includes(id)) {
          hoNames.add(name);
        }
      });
      allowedHos = Array.from(hoNames);
    }

    const collected = [];
    const pageSize = 1000;
    const totalToFetch = Math.min(elekhaDetailedTotal || maxRows, maxRows);
    for (let offset = 0; offset < totalToFetch; offset += pageSize) {
      const { data, error: rpcErr } = await supabase.rpc('get_elekha_detailed_page', {
        p_search: elekhaDebouncedSearch || '',
        p_month: elekhaDetailMonth || 'All',
        p_region: filterRegion || 'All',
        p_ddo: filterDdoCode.trim() || '',
        p_ho: elekhaDetailHo || 'All',
        p_division: elekhaDetailDivision || 'All',
        p_hoa: filterHoa.trim() || '',
        p_allowed_hos: allowedHos,
        p_limit: pageSize,
        p_offset: offset
      });
      if (rpcErr) throw rpcErr;
      const rows = Array.isArray(data?.rows) ? data.rows.map(enrichElekhaRow) : [];
      collected.push(...rows);
      if (rows.length < pageSize) break;
    }
    return collected;
  };

  // PDF Export for e-Lekha Transactions Table
  const handleExportElekhaPDF = async () => {
    const esc = (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const num = (v) => (typeof v === 'number' ? v.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : esc(v || '–'));
    const isConsol = elekhaViewMode === 'consolidated';
    const w = window.open('', '_blank');
    if (!w) { alert('Please allow pop-ups to export the PDF.'); return; }

    if (isConsol) {
      const rowsHtml = filteredElekhaData.map(r => `
        <tr>
          <td>${esc(r['Month'])}</td>
          <td>${esc(r['Region'])}</td>
          <td>${esc(r['DDO Code'])}</td>
          <td>${esc(r['HO'])}</td>
          <td>${esc(r['Division'])}</td>
          <td>${esc(r['HOA'])}</td>
          <td>${esc(r['Description'])}</td>
          <td style="text-align:right;">${esc(r.txnCount)}</td>
          <td style="text-align:right;">${num(r.totalReceipt)}</td>
          <td style="text-align:right;">${num(r.totalPayment)}</td>
          <td style="text-align:right;">${num(r.netDiff)}</td>
        </tr>`).join('');
      w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>e-Lekha Consolidated Report</title>
        <style>
          @page { size: A4 landscape; margin: 10mm; }
          body { font-family: Arial, sans-serif; color: #1e1b4b; }
          h1 { font-size: 16px; margin: 0 0 4px; color: #6d28d9; }
          p { font-size: 10px; margin: 0 0 10px; color: #475569; }
          table { width: 100%; border-collapse: collapse; font-size: 8px; }
          th { background: #6d28d9; color: #fff; padding: 4px; text-align: left; }
          td { padding: 4px; border-bottom: 1px solid #e2e8f0; }
          tr:nth-child(even) td { background: #f5f3ff; }
        </style></head><body>
        <h1>e-Lekha Consolidated Summary (Month + HO + Division + HOA)</h1>
        <p>${filteredElekhaData.length} consolidated rows • Generated ${new Date().toLocaleString('en-IN')}</p>
        <table><thead><tr>
          <th>Month</th><th>Region</th><th>DDO Code</th><th>HO</th><th>Division</th><th>HOA</th><th>Description</th><th>Txns</th><th>Receipts</th><th>Payments</th><th>Net Diff</th>
        </tr></thead><tbody>${rowsHtml}</tbody></table>
        <script>window.onload = function () { setTimeout(function () { window.print(); }, 300); };<\/script>
        </body></html>`);
      w.document.close();
      return;
    }

    const detailedRows = await fetchAllDetailedElekhaForExport(2500);
    const rowsHtml = detailedRows.map(r => `
      <tr>
        <td>${esc(r['TE Number'])}</td>
        <td>${esc(r['Txn Date'])}</td>
        <td>${esc(r['Month'])}</td>
        <td>${esc(r['Region'])}</td>
        <td>${esc(r['DDO Code'])}</td>
        <td>${esc(r['HO'])}</td>
        <td>${esc(r['Division'])}</td>
        <td>${esc(r['HOA'])}</td>
        <td>${esc(r['Description'])}</td>
        <td style="text-align:right;">${esc(r['Receipt (Rs.)'])}</td>
        <td style="text-align:right;">${esc(r['Payment (Rs.)'])}</td>
        <td>${esc(r['Remark'])}</td>
      </tr>`).join('');
    w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>e-Lekha Transactions Report</title>
      <style>
        @page { size: A4 landscape; margin: 10mm; }
        body { font-family: Arial, sans-serif; color: #1e1b4b; }
        h1 { font-size: 16px; margin: 0 0 4px; color: #6d28d9; }
        p { font-size: 10px; margin: 0 0 10px; color: #475569; }
        table { width: 100%; border-collapse: collapse; font-size: 8px; }
        th { background: #6d28d9; color: #fff; padding: 4px; text-align: left; }
        td { padding: 4px; border-bottom: 1px solid #e2e8f0; }
        tr:nth-child(even) td { background: #f5f3ff; }
      </style></head><body>
      <h1>e-Lekha Transactions Report</h1>
      <p>${detailedRows.length} of ${elekhaDetailedTotal} matching records • Generated ${new Date().toLocaleString('en-IN')}</p>
      <table><thead><tr>
        <th>TE Number</th><th>Txn Date</th><th>Month</th><th>Region</th><th>DDO Code</th><th>HO</th><th>Division</th><th>HOA</th><th>Description</th><th>Receipts</th><th>Payments</th><th>Remark</th>
      </tr></thead><tbody>${rowsHtml}</tbody></table>
      <script>window.onload = function () { setTimeout(function () { window.print(); }, 300); };<\/script>
      </body></html>`);
    w.document.close();
  };

  // PDF Export for Vertical Revenue Report
  const handleExportRevenuePDF = () => {
    if (!verticalRevenueReportData) return;
    const { uniqueUnits, categoriesOrder, groupedHoas, p1Totals, p2Totals, p1CatTotals, p2CatTotals, rowP1Gross, rowP2Gross, catP1Gross, catP2Gross, grandP1Gross, grandP2Gross, unitP1Gross, unitP2Gross } = verticalRevenueReportData;
    const esc = (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const num = (v) => (typeof v === 'number' ? v.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : esc(v || '–'));

    let rowsHtml = '';
    categoriesOrder.forEach(cat => {
      const hoas = groupedHoas[cat] || [];
      if (generatedConfig.reportType === 'Detail') {
        hoas.forEach(hoa => {
          const hoaCode = String(hoa['HOA Code'] || '').trim();
          rowsHtml += `<tr><td>${esc(cat)}</td><td>${esc(hoaCode)}</td><td>${esc(hoa['Description'] || '')}</td>`;
          uniqueUnits.forEach(g => {
            const v1 = p1Totals[`${hoaCode}_${g.name}`] || 0;
            const v2 = p2Totals[`${hoaCode}_${g.name}`] || 0;
            rowsHtml += `<td style="text-align:right;">${num(v1)}</td><td style="text-align:right;">${num(v2)}</td>`;
          });
          rowsHtml += `<td style="text-align:right;font-weight:bold;">${num(rowP1Gross[hoaCode] || 0)}</td><td style="text-align:right;font-weight:bold;">${num(rowP2Gross[hoaCode] || 0)}</td></tr>`;
        });
      }
      rowsHtml += `<tr style="background:#ede9fe;font-weight:bold;"><td>${esc(cat)} Total</td><td></td><td></td>`;
      uniqueUnits.forEach(g => {
        const c1 = p1CatTotals[`${cat}_${g.name}`] || 0;
        const c2 = p2CatTotals[`${cat}_${g.name}`] || 0;
        rowsHtml += `<td style="text-align:right;">${num(c1)}</td><td style="text-align:right;">${num(c2)}</td>`;
      });
      rowsHtml += `<td style="text-align:right;">${num(catP1Gross[cat] || 0)}</td><td style="text-align:right;">${num(catP2Gross[cat] || 0)}</td></tr>`;
    });

    rowsHtml += `<tr style="background:#ddd6fe;font-weight:800;"><td>GROSS TOTAL</td><td></td><td></td>`;
    uniqueUnits.forEach(g => {
      rowsHtml += `<td style="text-align:right;">${num(unitP1Gross[g.name] || 0)}</td><td style="text-align:right;">${num(unitP2Gross[g.name] || 0)}</td>`;
    });
    rowsHtml += `<td style="text-align:right;">${num(grandP1Gross)}</td><td style="text-align:right;">${num(grandP2Gross)}</td></tr>`;

    let unitColsHeader = '';
    uniqueUnits.forEach(g => {
      unitColsHeader += `<th colspan="2" style="text-align:center;">${esc(g.label)}</th>`;
    });
    let subColsHeader = '';
    uniqueUnits.forEach(() => {
      subColsHeader += `<th style="text-align:right;">${getPeriodLabel(1)}</th><th style="text-align:right;">${getPeriodLabel(2)}</th>`;
    });

    const w = window.open('', '_blank');
    if (!w) { alert('Please allow pop-ups to export the PDF.'); return; }
    w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Vertical Revenue Matrix Report</title>
      <style>
        @page { size: A4 landscape; margin: 10mm; }
        body { font-family: Arial, sans-serif; color: #1e1b4b; }
        h1 { font-size: 16px; margin: 0 0 4px; color: #6d28d9; }
        p { font-size: 10px; margin: 0 0 10px; color: #475569; }
        table { width: 100%; border-collapse: collapse; font-size: 8px; }
        th { background: #6d28d9; color: #fff; padding: 4px; text-align: left; }
        td { padding: 4px; border-bottom: 1px solid #e2e8f0; }
      </style></head><body>
      <h1>Vertical Revenue Matrix Report</h1>
      <p>Period: ${getPeriodLabel(1)} vs ${getPeriodLabel(2)} • Generated ${new Date().toLocaleString('en-IN')}</p>
      <table><thead>
        <tr><th rowspan="2">Category</th><th rowspan="2">HOA</th><th rowspan="2">Description</th>${unitColsHeader}<th colspan="2" style="text-align:center;">Gross Total</th></tr>
        <tr>${subColsHeader}<th style="text-align:right;">${getPeriodLabel(1)}</th><th style="text-align:right;">${getPeriodLabel(2)}</th></tr>
      </thead><tbody>${rowsHtml}</tbody></table>
      <script>window.onload = function () { setTimeout(function () { window.print(); }, 300); };<\/script>
      </body></html>`);
    w.document.close();
  };
  // CSV Export for e-Lekha Transactions Table
  const handleExportElekhaCSV = async () => {
    const csvRows = [];
    const isConsol = elekhaViewMode === 'consolidated';
    if (isConsol) {
      const header = ['Month', 'Region', 'DDO Code', 'HO', 'Division', 'HOA', 'Description', 'Txns', 'Receipts', 'Payments', 'Net Diff'];
      csvRows.push(header.map(h => `"${h.replace(/"/g, '""')}"`).join(','));
      filteredElekhaData.forEach(row => {
        const line = [row.Month, row.Region, row['DDO Code'], row.HO, row.Division, row.HOA, row.Description, row.txnCount, row.totalReceipt, row.totalPayment, row.netDiff];
        csvRows.push(line.map(val => `"${String(val ?? '').replace(/"/g, '""')}"`).join(','));
      });
    } else {
      const detailedRows = await fetchAllDetailedElekhaForExport(15000);
      const header = ['TE Number', 'Txn Date', 'Month', 'Region', 'DDO Code', 'HO', 'Division', 'HOA', 'Description', 'Receipts', 'Payments', 'Remark'];
      csvRows.push(header.map(h => `"${h.replace(/"/g, '""')}"`).join(','));
      detailedRows.forEach(row => {
        const line = [
          row['TE Number'], row['Txn Date'], row['Month'], row['Region'], row['DDO Code'], row['HO'], row['Division'], row['HOA'], row['Description'],
          row['Receipt (Rs.)'], row['Payment (Rs.)'], row['Remark']
        ];
        csvRows.push(line.map(val => `"${String(val || '').replace(/"/g, '""')}"`).join(','));
      });
    }

    const blob = new Blob([csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', isConsol ? 'e-Lekha_Consolidated_Export.csv' : 'e-Lekha_Transactions_Export.csv');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Excel Export for e-Lekha Transactions Table
  const handleExportElekhaExcel = async () => {
    const isConsol = elekhaViewMode === 'consolidated';
    if (isConsol) {
      const exportData = filteredElekhaData.map(row => ({
        'Month': row.Month || '–',
        'Region': row.Region || '–',
        'DDO Code': row['DDO Code'] || '–',
        'HO': row.HO || '–',
        'Division': row.Division || '–',
        'HOA': row.HOA || '–',
        'Description': row.Description || '–',
        'Txns': row.txnCount ?? 0,
        'Receipt (Rs.)': row.totalReceipt ?? 0,
        'Payment (Rs.)': row.totalPayment ?? 0,
        'Net Diff (Rs.)': row.netDiff ?? 0
      }));
      const worksheet = XLSX.utils.json_to_sheet(exportData);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'e-Lekha Consolidated');
      XLSX.writeFile(workbook, 'e-Lekha_Consolidated_Export.xlsx');
      return;
    }

    const detailedRows = await fetchAllDetailedElekhaForExport(15000);
    const exportData = detailedRows.map(row => ({
      'TE Number': row['TE Number'] || '–',
      'Txn Date': row['Txn Date'] || '–',
      'Month': row['Month'] || '–',
      'Region': row['Region'] || '–',
      'DDO Code': row['DDO Code'] || '–',
      'HO': row['HO'] || '–',
      'Division': row['Division'] || '–',
      'HOA': row['HOA'] || '–',
      'Description': row['Description'] || '–',
      'Receipt (Rs.)': parseNumber(row['Receipt (Rs.)']),
      'Payment (Rs.)': parseNumber(row['Payment (Rs.)']),
      'Remark': row['Remark'] || '–'
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'e-Lekha Transactions');
    XLSX.writeFile(workbook, 'e-Lekha_Transactions_Export.xlsx');
  };

  // CSV Export for Vertical Revenue Comparison Matrix
  const handleExportCSV = () => {
    if (!verticalRevenueReportData) return;
    const { uniqueUnits, categoriesOrder, groupedHoas, p1Totals, p2Totals, p1CatTotals, p2CatTotals, rowP1Gross, rowP2Gross, catP1Gross, catP2Gross, grandP1Gross, grandP2Gross, unitP1Gross, unitP2Gross } = verticalRevenueReportData;

    const csvRows = [];

    // Flat Header
    const header = ['Category', 'HOA', 'Description'];
    uniqueUnits.forEach(g => {
      header.push(`${g.label} (${getPeriodLabel(1)})`);
      header.push(`${g.label} (${getPeriodLabel(2)})`);
    });
    header.push(`Gross Total (${getPeriodLabel(1)})`);
    header.push(`Gross Total (${getPeriodLabel(2)})`);
    csvRows.push(header.map(h => `"${h.replace(/"/g, '""')}"`).join(','));

    // Rows
    categoriesOrder.forEach(cat => {
      const hoas = groupedHoas[cat] || [];

      // If Detail, show individual HOAs
      if (generatedConfig.reportType === 'Detail') {
        hoas.forEach(hoa => {
          const hoaCode = String(hoa['HOA Code'] || '').trim();
          const row = [cat, hoaCode, hoa['Description']];
          uniqueUnits.forEach(g => {
            const v1 = p1Totals[`${hoaCode}_${g.name}`] || 0;
            const v2 = p2Totals[`${hoaCode}_${g.name}`] || 0;
            row.push(v1);
            row.push(v2);
          });
          row.push(rowP1Gross[hoaCode] || 0);
          row.push(rowP2Gross[hoaCode] || 0);
          csvRows.push(row.map(r => `"${String(r).replace(/"/g, '""')}"`).join(','));
        });
      }

      // Subtotal Row
      const subtotalRow = [`${cat} Total`, '', ''];
      uniqueUnits.forEach(g => {
        const c1 = p1CatTotals[`${cat}_${g.name}`] || 0;
        const c2 = p2CatTotals[`${cat}_${g.name}`] || 0;
        subtotalRow.push(c1);
        subtotalRow.push(c2);
      });
      subtotalRow.push(catP1Gross[cat] || 0);
      subtotalRow.push(catP2Gross[cat] || 0);
      csvRows.push(subtotalRow.map(r => `"${String(r).replace(/"/g, '""')}"`).join(','));
    });

    // Grand Total Row
    const grandRow = ['GROSS TOTAL', '', ''];
    uniqueUnits.forEach(g => {
      grandRow.push(unitP1Gross[g.name] || 0);
      grandRow.push(unitP2Gross[g.name] || 0);
    });
    grandRow.push(grandP1Gross);
    grandRow.push(grandP2Gross);
    csvRows.push(grandRow.map(r => `"${String(r).replace(/"/g, '""')}"`).join(','));

    const blob = new Blob([csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);

    const rangeText = generatedConfig.type === 'Month'
      ? `P1_${generatedConfig.p1From}_to_${generatedConfig.p1To}_P2_${generatedConfig.p2From}_to_${generatedConfig.p2To}`
      : `P1_${generatedConfig.p1FromDate}_to_${generatedConfig.p1ToDate}_P2_${generatedConfig.p2FromDate}_to_${generatedConfig.p2ToDate}`;

    link.setAttribute('download', `Vertical_Revenue_Report_${rangeText}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Excel Export for Vertical Revenue Matrix
  const handleExportExcel = () => {
    if (!verticalRevenueReportData) return;
    const { uniqueUnits, categoriesOrder, groupedHoas, p1Totals, p2Totals, p1CatTotals, p2CatTotals, rowP1Gross, rowP2Gross, catP1Gross, catP2Gross, grandP1Gross, grandP2Gross, unitP1Gross, unitP2Gross } = verticalRevenueReportData;

    const aoaData = [];

    // Header Row 1
    const headerRow1 = ['Category', 'HOA', 'Description'];
    uniqueUnits.forEach(g => {
      headerRow1.push(g.label, '');
    });
    headerRow1.push('Gross Total', '');
    aoaData.push(headerRow1);

    // Header Row 2
    const headerRow2 = ['', '', ''];
    uniqueUnits.forEach(() => {
      headerRow2.push(getPeriodLabel(1), getPeriodLabel(2));
    });
    headerRow2.push(getPeriodLabel(1), getPeriodLabel(2));
    aoaData.push(headerRow2);

    // Data Rows
    categoriesOrder.forEach(cat => {
      const hoas = groupedHoas[cat] || [];

      // If Detail, show individual HOAs
      if (generatedConfig.reportType === 'Detail') {
        hoas.forEach(hoa => {
          const hoaCode = String(hoa['HOA Code'] || '').trim();
          const row = [cat, hoaCode, hoa['Description'] || ''];
          uniqueUnits.forEach(g => {
            const v1 = p1Totals[`${hoaCode}_${g.name}`] || 0;
            const v2 = p2Totals[`${hoaCode}_${g.name}`] || 0;
            row.push(v1 ? Number(v1.toFixed(2)) : 0);
            row.push(v2 ? Number(v2.toFixed(2)) : 0);
          });
          const g1 = rowP1Gross[hoaCode] || 0;
          const g2 = rowP2Gross[hoaCode] || 0;
          row.push(g1 ? Number(g1.toFixed(2)) : 0);
          row.push(g2 ? Number(g2.toFixed(2)) : 0);
          aoaData.push(row);
        });
      }

      // Subtotal Row
      const subtotalRow = [`${cat} Total`, '', ''];
      uniqueUnits.forEach(g => {
        const c1 = p1CatTotals[`${cat}_${g.name}`] || 0;
        const c2 = p2CatTotals[`${cat}_${g.name}`] || 0;
        subtotalRow.push(c1 ? Number(c1.toFixed(2)) : 0);
        subtotalRow.push(c2 ? Number(c2.toFixed(2)) : 0);
      });
      const cg1 = catP1Gross[cat] || 0;
      const cg2 = catP2Gross[cat] || 0;
      subtotalRow.push(cg1 ? Number(cg1.toFixed(2)) : 0);
      subtotalRow.push(cg2 ? Number(cg2.toFixed(2)) : 0);
      aoaData.push(subtotalRow);
    });

    // Grand Total Bottom Row
    const grandRow = ['GROSS TOTAL', '', ''];
    uniqueUnits.forEach(g => {
      const u1 = unitP1Gross[g.name] || 0;
      const u2 = unitP2Gross[g.name] || 0;
      grandRow.push(u1 ? Number(u1.toFixed(2)) : 0);
      grandRow.push(u2 ? Number(u2.toFixed(2)) : 0);
    });
    grandRow.push(grandP1Gross ? Number(grandP1Gross.toFixed(2)) : 0);
    grandRow.push(grandP2Gross ? Number(grandP2Gross.toFixed(2)) : 0);
    aoaData.push(grandRow);

    const worksheet = XLSX.utils.aoa_to_sheet(aoaData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Vertical Revenue Report');

    const rangeText = generatedConfig.type === 'Month'
      ? `P1_${generatedConfig.p1From}_to_${generatedConfig.p1To}_P2_${generatedConfig.p2From}_to_${generatedConfig.p2To}`
      : `P1_${generatedConfig.p1FromDate}_to_${generatedConfig.p1ToDate}_P2_${generatedConfig.p2FromDate}_to_${generatedConfig.p2ToDate}`;

    XLSX.writeFile(workbook, `Vertical_Revenue_Report_${rangeText}.xlsx`);
  };

  if (isLoading) {
    return (
      <div className="loader-container cebar-loader" style={{ minHeight: '80vh' }}>
        <div className="seal-loader">
          <div className="seal-ring ring-outer"></div>
          <div className="seal-ring ring-inner"></div>
          <div className="seal-core">🪙</div>
        </div>
        <h2 className="loader-title">CEBAR</h2>
        <p className="loader-subtitle">Reconciling Budget &amp; e-Lekha Ledgers…</p>
        <div className="loader-progress-track">
          <div className="loader-progress-fill"></div>
        </div>
        <div className="loader-steps">
          <span>Budget</span>
          <span className="loader-dot">•</span>
          <span>e-Lekha</span>
          <span className="loader-dot">•</span>
          <span>Revenue Mapping</span>
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div className="dashboard-container" style={{ textAlign: 'center', padding: '5rem 2rem' }}>
        <div className="empty-state">
          <AlertCircle size={48} style={{ color: 'var(--color-error)' }} />
          <h2 style={{ color: 'var(--text-primary)' }}>Loading Failed</h2>
          <p style={{ maxWidth: '500px' }}>{error}</p>
          <button className="pg-btn" onClick={() => window.location.reload()} style={{ marginTop: '1.5rem' }}>
            <RefreshCw size={16} /> Retry Reload
          </button>
        </div>
      </div>
    );
  }

  if (!isLoggedIn) {
    return (
      <div style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        minHeight: '100vh',
        backgroundColor: 'var(--bg-app)',
        fontFamily: 'var(--font-sans)',
        padding: '20px',
        position: 'relative'
      }}>
        <div style={{
          width: '100%',
          maxWidth: '450px',
          backgroundColor: 'var(--bg-card)',
          borderRadius: 'var(--radius-lg)',
          padding: '40px',
          boxShadow: 'var(--shadow-premium)',
          border: '1px solid var(--border-color)',
          textAlign: 'center'
        }}>
          <div style={{ fontSize: '3rem', marginBottom: '20px' }}>🪙</div>
          <h1 style={{
            fontFamily: 'var(--font-display)',
            fontSize: '1.8rem',
            fontWeight: 800,
            color: 'var(--text-primary)',
            marginBottom: '10px'
          }}>CEBAR</h1>
          <p style={{
            fontSize: '0.9rem',
            color: 'var(--text-secondary)',
            marginBottom: '30px',
            lineHeight: '1.4'
          }}>
            Circle Expenditure, Budget and Accounting Review
          </p>

          <form onSubmit={handleLogin} style={{ display: 'flex', flexDirection: 'column', gap: '20px', textAlign: 'left' }}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <label style={{ fontSize: '0.8rem', fontWeight: 600, color: 'var(--text-secondary)' }}>User ID</label>
              <div style={{ position: 'relative' }}>
                <User size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                <input
                  type="text"
                  placeholder="Enter 8-digit User ID"
                  value={loginUserId}
                  onChange={(e) => setLoginUserId(e.target.value.replace(/\D/g, '').substring(0, 8))}
                  className="custom-input"
                  style={{ paddingLeft: '38px', width: '100%', height: '42px', boxSizing: 'border-box' }}
                />
              </div>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <label style={{ fontSize: '0.8rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Password</label>
              <div style={{ position: 'relative' }}>
                <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                <input
                  type={showPassword ? 'text' : 'password'}
                  placeholder="Enter Password"
                  value={loginPassword}
                  onChange={(e) => setLoginPassword(e.target.value)}
                  className="custom-input"
                  style={{ paddingLeft: '38px', paddingRight: '40px', width: '100%', height: '42px', boxSizing: 'border-box' }}
                />
                <button
                  type="button"
                  onClick={() => setShowPassword(!showPassword)}
                  style={{
                    position: 'absolute',
                    right: '12px',
                    top: '50%',
                    transform: 'translateY(-50%)',
                    background: 'none',
                    border: 'none',
                    color: 'var(--text-muted)',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center'
                  }}
                >
                  {showPassword ? <EyeOff size={16} /> : <Eye size={16} />}
                </button>
              </div>
            </div>

            {loginError && (
              <div style={{
                color: 'var(--color-error)',
                fontSize: '0.85rem',
                backgroundColor: 'rgba(239, 68, 68, 0.1)',
                padding: '10px',
                borderRadius: 'var(--radius-sm)',
                border: '1px solid rgba(239, 68, 68, 0.2)',
                display: 'flex',
                alignItems: 'center',
                gap: '8px'
              }}>
                <AlertTriangle size={16} />
                <span>{loginError}</span>
              </div>
            )}

            <button
              type="submit"
              className="pg-btn"
              style={{
                width: '100%',
                height: '42px',
                backgroundColor: 'var(--color-primary)',
                color: '#14210f',
                fontWeight: 'bold',
                border: 'none',
                marginTop: '10px',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                textAlign: 'center'
              }}
            >
              Sign In
            </button>
          </form>
        </div>

        <div style={{
          position: 'absolute',
          bottom: '20px',
          right: '20px',
          fontSize: '0.75rem',
          color: 'var(--text-muted)',
          textAlign: 'right',
          fontFamily: 'monospace',
          maxWidth: '300px',
          lineHeight: '1.4'
        }}>
          Desigend and developed by Vishal Gorvadiya, AAO, O/o The Cheif PMG, Ahd.
        </div>
      </div>
    );
  }

  if (currentUser && currentUser.needs_password_change) {
    return (
      <div style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        minHeight: '100vh',
        backgroundColor: 'var(--bg-app)',
        fontFamily: 'var(--font-sans)',
        padding: '20px',
        position: 'relative'
      }}>
        <div style={{
          width: '100%',
          maxWidth: '450px',
          backgroundColor: 'var(--bg-card)',
          borderRadius: 'var(--radius-lg)',
          padding: '40px',
          boxShadow: 'var(--shadow-premium)',
          border: '1px solid var(--border-color)',
          textAlign: 'center'
        }}>
          <div style={{ fontSize: '3rem', marginBottom: '20px' }}>🔑</div>
          <h1 style={{
            fontFamily: 'var(--font-display)',
            fontSize: '1.5rem',
            fontWeight: 800,
            color: 'var(--text-primary)',
            marginBottom: '10px'
          }}>Change Password</h1>
          <p style={{
            fontSize: '0.85rem',
            color: 'var(--text-secondary)',
            marginBottom: '30px',
            lineHeight: '1.4'
          }}>
            For security reasons, you are required to change your password from the default <strong>Ahd@12345</strong> before accessing the dashboard.
          </p>

          <form onSubmit={handlePasswordChange} style={{ display: 'flex', flexDirection: 'column', gap: '20px', textAlign: 'left' }}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <label style={{ fontSize: '0.8rem', fontWeight: 600, color: 'var(--text-secondary)' }}>New Password</label>
              <div style={{ position: 'relative' }}>
                <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                <input
                  type="password"
                  placeholder="Enter New Password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  className="custom-input"
                  style={{ paddingLeft: '38px', width: '100%', height: '42px', boxSizing: 'border-box' }}
                />
              </div>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
              <label style={{ fontSize: '0.8rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Confirm New Password</label>
              <div style={{ position: 'relative' }}>
                <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                <input
                  type="password"
                  placeholder="Confirm New Password"
                  value={confirmNewPassword}
                  onChange={(e) => setConfirmNewPassword(e.target.value)}
                  className="custom-input"
                  style={{ paddingLeft: '38px', width: '100%', height: '42px', boxSizing: 'border-box' }}
                />
              </div>
            </div>

            {passwordChangeError && (
              <div style={{
                color: 'var(--color-error)',
                fontSize: '0.85rem',
                backgroundColor: 'rgba(239, 68, 68, 0.1)',
                padding: '10px',
                borderRadius: 'var(--radius-sm)',
                border: '1px solid rgba(239, 68, 68, 0.2)',
                display: 'flex',
                alignItems: 'center',
                gap: '8px'
              }}>
                <AlertTriangle size={16} />
                <span>{passwordChangeError}</span>
              </div>
            )}

            <button
              type="submit"
              className="pg-btn"
              style={{
                width: '100%',
                height: '42px',
                backgroundColor: 'var(--color-primary)',
                color: '#14210f',
                fontWeight: 'bold',
                border: 'none',
                marginTop: '10px'
              }}
            >
              Update Password
            </button>
          </form>
        </div>
      </div>
    );
  }

  return (
    <div className="dashboard-container">

      {/* Tab switch overlay */}
      {isTabProcessing && (
        <div className="tab-processing-overlay" role="status" aria-live="polite">
          <div className="tab-processing-card">
            <div className="tab-processing-spinner"></div>
            <div className="tab-processing-text">Processing... Please Wait</div>
          </div>
        </div>
      )}

      {/* 1. Header Area */}
      <header className="dashboard-header">
        <div className="header-left">
          <h1>🪙 CEBAR - Circle Expenditure, Budget and Accounting Review</h1>
        </div>
        <div className="header-right" style={{ display: 'flex', alignItems: 'center', gap: '15px' }}>
          {currentUser && (
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '0.85rem' }}>
              <div
                className="user-badge-container"
                style={{ position: 'relative', display: 'inline-block' }}
                onMouseEnter={() => setShowUserTooltip(true)}
                onMouseLeave={() => setShowUserTooltip(false)}
              >
                <span className="user-badge" style={{
                  backgroundColor: 'var(--bg-input)',
                  border: '1px solid var(--border-color)',
                  padding: '4px 10px',
                  borderRadius: 'var(--radius-sm)',
                  fontWeight: 600,
                  color: 'var(--text-secondary)',
                  cursor: 'help'
                }}>
                  👤 {currentUser.name.toUpperCase()} ({currentUser.type})
                </span>

                {showUserTooltip && (
                  <div className="user-tooltip" style={{
                    position: 'absolute',
                    top: '100%',
                    right: 0,
                    marginTop: '8px',
                    backgroundColor: 'var(--bg-input)',
                    border: '1px solid var(--border-color)',
                    borderRadius: 'var(--radius-sm)',
                    padding: '12px 16px',
                    boxShadow: 'var(--shadow-premium)',
                    zIndex: 2000,
                    minWidth: '240px',
                    textAlign: 'left',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: '6px',
                    fontSize: '0.8rem',
                    lineHeight: '1.4',
                    color: 'var(--text-primary)'
                  }}>
                    <div style={{ borderBottom: '1px solid var(--border-color)', paddingBottom: '4px', marginBottom: '4px', fontWeight: 'bold', color: 'var(--color-primary)' }}>
                      User Profile Details
                    </div>
                    <div><strong>User ID:</strong> {currentUser.user_id}</div>
                    <div><strong>Name:</strong> {currentUser.name}</div>
                    <div><strong>Mobile No:</strong> {currentUser.mobile_no || '–'}</div>
                    <div><strong>Office:</strong> {currentUser.office || '–'}</div>
                    <div><strong>Type:</strong> {currentUser.type === 'SA' ? 'Super Admin (SA)' : 'Reader (View)'}</div>
                  </div>
                )}
              </div>
              <button
                onClick={() => {
                  setVCurrentPassword('');
                  setVNewPassword('');
                  setVConfirmNewPassword('');
                  setVPasswordChangeError('');
                  setShowChangePasswordModal(true);
                }}
                className="pg-btn"
                style={{
                  height: '32px',
                  backgroundColor: 'var(--bg-input)',
                  color: 'var(--text-secondary)',
                  border: '1px solid var(--border-color)',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '6px',
                  cursor: 'pointer'
                }}
                title="Change Password"
              >
                <Key size={14} /> Change Password
              </button>
              <button
                onClick={handleLogout}
                className="pg-btn"
                style={{
                  height: '32px',
                  backgroundColor: 'rgba(239, 68, 68, 0.1)',
                  color: 'var(--color-error)',
                  border: '1px solid rgba(239, 68, 68, 0.2)',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '6px',
                  cursor: 'pointer'
                }}
                title="Log Out"
              >
                <LogOut size={14} /> Logout
              </button>
            </div>
          )}
          <button
            className="theme-toggle-btn"
            onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}
            title="Toggle Theme"
            style={{ height: '32px', width: '32px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}
          >
            {theme === 'dark' ? <Sun size={18} /> : <Moon size={18} />}
          </button>
        </div>
      </header>

      {/* 3. Global Control & Navigation Panel */}
      <div className="controls-panel">
        <div className="tab-navigation">
          {hasRight('budget') && (
            <button
              className={`tab-btn ${activeTab === 'budget' ? 'active' : ''}`}
              onClick={() => switchTab('budget')}
            >
              <BarChart2 size={16} /> Budget Report
            </button>
          )}
          {hasRight('elekha') && (
            <button
              className={`tab-btn ${activeTab === 'elekha' ? 'active' : ''}`}
              onClick={() => switchTab('elekha')}
            >
              <FileText size={16} /> e-Lekha Transactions
            </button>
          )}
          {hasRight('revenue') && (
            <button
              className={`tab-btn ${activeTab === 'revenue' ? 'active' : ''}`}
              onClick={() => switchTab('revenue')}
            >
              <Coins size={16} /> Vertical Revenue
              {IS_VERTICAL_REVENUE_UNDER_MAINTENANCE && (
                <span style={{
                  fontSize: '0.65rem',
                  padding: '2px 6px',
                  borderRadius: '10px',
                  backgroundColor: 'rgba(217, 154, 61, 0.2)',
                  color: 'var(--color-warning)',
                  fontWeight: 700,
                  marginLeft: '6px',
                  border: '1px solid rgba(217, 154, 61, 0.4)'
                }}>
                  Maintenance
                </span>
              )}
            </button>
          )}
          {currentUser && currentUser.type === 'SA' && hasRight('users') && (
            <button
              className={`tab-btn ${activeTab === 'users' ? 'active' : ''}`}
              onClick={() => switchTab('users')}
            >
              <User size={16} /> User Management
            </button>
          )}
          {currentUser && currentUser.type === 'SA' && hasRight('sync') && (
            <button
              className={`tab-btn ${activeTab === 'sync' ? 'active' : ''}`}
              onClick={() => switchTab('sync')}
            >
              <RefreshCw size={16} /> Database Sync
            </button>
          )}
        </div>

        {/* Global Search Inputs based on active Tab */}
        {activeTab === 'elekha' && (
          <div className="filters-row">
            <div className="input-group">
              <Search className="input-icon" size={16} />
              <input
                type="text"
                placeholder="Search Region, DDO, HO, Division, HOA, Description..."
                className="custom-input"
                value={elekhaSearch}
                onChange={(e) => {
                  setElekhaSearch(e.target.value);
                  setElekhaPage(0);
                }}
                style={{ minWidth: '350px' }}
              />
            </div>
          </div>
        )}

        {activeTab === 'budget' && (
          <div className="filters-row">
            <div className="input-group">
              <Search className="input-icon" size={16} />
              <input
                type="text"
                placeholder="Search Office ID, Name of Unit, Region, HOA, Description..."
                className="custom-input"
                value={budgetSearch}
                onChange={(e) => {
                  setBudgetSearch(e.target.value);
                  setBudgetPage(0);
                }}
                style={{ minWidth: '350px' }}
              />
            </div>
          </div>
        )}
      </div>

      {/* 4. KPI Summaries Bar */}
      {activeTab === 'elekha' && (
        <div className="kpi-grid">
          <div className="kpi-card">
            <div className="kpi-info">
              <h4>Total Receipts (Revenue)</h4>
              <div className="kpi-value">{formatINR(elekhaKpis.totalReceipts)}</div>
            </div>
            <div className="kpi-icon-container allotted">
              <TrendingUp size={20} />
            </div>
          </div>
          <div className="kpi-card">
            <div className="kpi-info">
              <h4>Total Payments (Expenditure)</h4>
              <div className="kpi-value">{formatINR(elekhaKpis.totalPayments)}</div>
            </div>
            <div className="kpi-icon-container consumed">
              <Coins size={20} />
            </div>
          </div>
          <div className="kpi-card">
            <div className="kpi-info">
              <h4>Diff (Revenue - Expenditure)</h4>
              <div className="kpi-value" style={{ color: elekhaKpis.diff < 0 ? 'var(--color-error)' : 'var(--color-success)' }}>
                {formatINR(elekhaKpis.diff)}
              </div>
            </div>
            <div className="kpi-icon-container remaining">
              <CheckCircle size={20} />
            </div>
          </div>
        </div>
      )}

      {/* 5. Main Card Content Area */}
      <main className="main-card">
        {sqlMigrationWarning && (
          <div style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: '12px',
            padding: '12px 16px',
            marginBottom: '1rem',
            borderRadius: 'var(--radius-md)',
            backgroundColor: 'rgba(217, 154, 61, 0.14)',
            border: '1px solid rgba(217, 154, 61, 0.4)',
            color: 'var(--color-warning)',
            fontSize: '0.88rem'
          }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <AlertTriangle size={18} />
              <span>{sqlMigrationWarning}</span>
            </div>
            <button
              type="button"
              className="pg-btn"
              onClick={() => setSqlMigrationWarning('')}
              style={{ padding: '4px 10px', fontSize: '0.78rem' }}
            >
              Dismiss
            </button>
          </div>
        )}

        {/* Tab 1: Budget Report View (Consolidated by Office by default, Detailed toggleable) */}
        {activeTab === 'budget' && (
          <>
            {isBudgetLoading && (
              <div style={{ padding: '1rem', marginBottom: '0.75rem', borderRadius: 'var(--radius-md)', backgroundColor: 'rgba(201, 162, 39, 0.08)', border: '1px solid rgba(201, 162, 39, 0.25)', color: 'var(--text-primary)', fontSize: '0.9rem', display: 'flex', alignItems: 'center', gap: '10px' }}>
                <RefreshCw size={16} className="spin" /> Loading consolidated Budget Report data...
              </div>
            )}
            {/* Budget Summary Bar */}
            <div className="budget-summary-bar">
              <div className="budget-summary-card">
                <h5>Total APT Allotted</h5>
                <div className="value">{formatINR(budgetKpis.allotted)}</div>
              </div>
              <div className="budget-summary-card">
                <h5>Total APT Consumed</h5>
                <div className="value">{formatINR(budgetKpis.consumedAPT)}</div>
              </div>
              <div className="budget-summary-card">
                <h5>Total e-Lekha Consumed</h5>
                <div className="value">{formatINR(budgetKpis.consumedElekha)}</div>
              </div>
              <div className="budget-summary-card">
                <h5>Total Diff (APT - e-Lekha)</h5>
                <div className="value" style={{ color: budgetKpis.diff < 0 ? 'var(--color-error)' : 'inherit' }}>
                  {formatINR(budgetKpis.diff)}
                </div>
              </div>
              <div className="budget-summary-card">
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '6px', marginBottom: '4px' }}>
                  <h5 style={{ margin: 0 }}>Balance</h5>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '0.72rem' }}>
                    <label style={{ display: 'inline-flex', alignItems: 'center', gap: '3px', cursor: 'pointer', margin: 0, fontWeight: balanceType === 'elekha' ? 700 : 400, color: balanceType === 'elekha' ? 'var(--color-primary)' : 'var(--text-secondary)' }}>
                      <input
                        type="radio"
                        name="balanceBasisRadio"
                        value="elekha"
                        checked={balanceType === 'elekha'}
                        onChange={() => setBalanceType('elekha')}
                        style={{ cursor: 'pointer', margin: 0 }}
                      />
                      <span>e-Lekha</span>
                    </label>
                    <label style={{ display: 'inline-flex', alignItems: 'center', gap: '3px', cursor: 'pointer', margin: 0, fontWeight: balanceType === 'apt' ? 700 : 400, color: balanceType === 'apt' ? 'var(--color-primary)' : 'var(--text-secondary)' }}>
                      <input
                        type="radio"
                        name="balanceBasisRadio"
                        value="apt"
                        checked={balanceType === 'apt'}
                        onChange={() => setBalanceType('apt')}
                        style={{ cursor: 'pointer', margin: 0 }}
                      />
                      <span>APT</span>
                    </label>
                  </div>
                </div>
                <div className="value" style={{ color: budgetKpis.balance < 0 ? 'var(--color-error)' : 'inherit' }}>
                  {formatINR(budgetKpis.balance)}
                </div>
              </div>
              <div className="budget-summary-card rate">
                <h5>APT Util. Rate</h5>
                <div className="value">{budgetKpis.aptUtil.toFixed(1)}%</div>
              </div>
              <div className="budget-summary-card rate">
                <h5>e-Lekha Util. Rate</h5>
                <div className="value">{budgetKpis.elekhaUtil.toFixed(1)}%</div>
              </div>

            </div>

            {/* Scheme Fund & Non-Scheme Fund Single Line */}
            <div className="scheme-fund-bar" style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: '1rem',
              padding: '0.65rem 1.25rem',
              backgroundColor: 'var(--bg-card)',
              border: '1px solid var(--border-color)',
              borderRadius: 'var(--radius-md)',
              marginTop: '0.75rem',
              marginBottom: '0.75rem',
              flexWrap: 'wrap'
            }}>
              {/* Scheme Fund Group */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.85rem', flexWrap: 'wrap' }}>
                <span style={{
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  color: fundFilter === 'scheme' ? 'var(--color-primary)' : 'var(--text-primary)',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '5px'
                }}>
                  🏛️ Scheme Fund:
                </span>

                {/* Clickable Scheme Fund Allot button to filter table */}
                <button
                  type="button"
                  onClick={() => {
                    setFundFilter(prev => prev === 'scheme' ? 'all' : 'scheme');
                    setBudgetPage(0);
                  }}
                  title="Click to filter table by Scheme Fund. Click again to show all data."
                  style={{
                    cursor: 'pointer',
                    padding: '3px 10px',
                    borderRadius: 'var(--radius-sm)',
                    border: fundFilter === 'scheme' ? '2px solid var(--color-primary)' : '1px solid var(--border-color)',
                    backgroundColor: fundFilter === 'scheme' ? 'rgba(74, 222, 128, 0.15)' : 'var(--bg-input)',
                    color: fundFilter === 'scheme' ? 'var(--color-primary)' : 'var(--text-primary)',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontWeight: 600,
                    fontSize: '0.85rem',
                    transition: 'all 0.2s'
                  }}
                >
                  <span style={{ color: 'var(--text-secondary)' }}>Allotted:</span>
                  <strong style={{ color: fundFilter === 'scheme' ? 'var(--color-primary)' : 'inherit' }}>
                    {formatINR(schemeFundKpis.schemeAllotted)}
                  </strong>
                  {fundFilter === 'scheme' && (
                    <span style={{ fontSize: '0.75rem', backgroundColor: 'var(--color-primary)', color: '#14210f', padding: '1px 5px', borderRadius: '3px', fontWeight: 'bold' }}>
                      ✓
                    </span>
                  )}
                </button>

                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '0.85rem' }}>
                  <span style={{ color: 'var(--text-secondary)' }}>Consumed:</span>
                  <strong style={{ color: 'var(--color-primary)' }}>{formatINR(schemeFundKpis.schemeConsumed)}</strong>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '0.85rem' }}>
                  <span style={{ color: 'var(--text-secondary)' }}>% Used:</span>
                  <strong style={{
                    color: schemeFundKpis.schemePct > 100 ? 'var(--color-error)' : schemeFundKpis.schemePct >= 85 ? 'var(--color-warning)' : 'var(--color-success)'
                  }}>
                    {schemeFundKpis.schemePct.toFixed(1)}%
                  </strong>
                </div>
              </div>

              {/* Vertical divider */}
              <div style={{ width: '1px', height: '22px', backgroundColor: 'var(--border-color)' }}></div>

              {/* Non-Scheme Fund Group */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.85rem', flexWrap: 'wrap' }}>
                <span style={{
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  color: fundFilter === 'non-scheme' ? 'var(--color-primary)' : 'var(--text-primary)',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '5px'
                }}>
                  📁 Non-Scheme Fund:
                </span>

                {/* Clickable Non-Scheme Fund Allot button to filter table */}
                <button
                  type="button"
                  onClick={() => {
                    setFundFilter(prev => prev === 'non-scheme' ? 'all' : 'non-scheme');
                    setBudgetPage(0);
                  }}
                  title="Click to filter table by Non-Scheme Fund. Click again to show all data."
                  style={{
                    cursor: 'pointer',
                    padding: '3px 10px',
                    borderRadius: 'var(--radius-sm)',
                    border: fundFilter === 'non-scheme' ? '2px solid var(--color-primary)' : '1px solid var(--border-color)',
                    backgroundColor: fundFilter === 'non-scheme' ? 'rgba(74, 222, 128, 0.15)' : 'var(--bg-input)',
                    color: fundFilter === 'non-scheme' ? 'var(--color-primary)' : 'var(--text-primary)',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontWeight: 600,
                    fontSize: '0.85rem',
                    transition: 'all 0.2s'
                  }}
                >
                  <span style={{ color: 'var(--text-secondary)' }}>Allotted:</span>
                  <strong style={{ color: fundFilter === 'non-scheme' ? 'var(--color-primary)' : 'inherit' }}>
                    {formatINR(schemeFundKpis.nonSchemeAllotted)}
                  </strong>
                  {fundFilter === 'non-scheme' && (
                    <span style={{ fontSize: '0.75rem', backgroundColor: 'var(--color-primary)', color: '#14210f', padding: '1px 5px', borderRadius: '3px', fontWeight: 'bold' }}>
                      ✓
                    </span>
                  )}
                </button>

                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '0.85rem' }}>
                  <span style={{ color: 'var(--text-secondary)' }}>Consumed:</span>
                  <strong style={{ color: 'var(--color-primary)' }}>{formatINR(schemeFundKpis.nonSchemeConsumed)}</strong>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '0.85rem' }}>
                  <span style={{ color: 'var(--text-secondary)' }}>% Used:</span>
                  <strong style={{
                    color: schemeFundKpis.nonSchemePct > 100 ? 'var(--color-error)' : schemeFundKpis.nonSchemePct >= 85 ? 'var(--color-warning)' : 'var(--color-success)'
                  }}>
                    {schemeFundKpis.nonSchemePct.toFixed(1)}%
                  </strong>
                </div>
              </div>

              {/* Consumed Option dropdown (apt / elekha, default elekha) */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginLeft: 'auto' }}>
                <span style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>Consumed View:</span>
                <select
                  value={schemeConsumedSource}
                  onChange={(e) => setSchemeConsumedSource(e.target.value)}
                  className="custom-select"
                  style={{ padding: '2px 8px', fontSize: '0.78rem', height: '28px' }}
                >
                  <option value="elekha">e-Lekha Consumed</option>
                  <option value="apt">APT Consumed</option>
                </select>
              </div>
            </div>

            {/* Percentage Search & Global filters bar */}
            <div className="pct-search-container bubble-row">
              {/* % Consumed Filter Bubble (without title) */}
              <div className="filter-bubble bubble-pct">
                <div className="bubble-body">
                  <select
                    className="custom-select"
                    value={pctSearchType}
                    onChange={(e) => setPctSearchType(e.target.value)}
                    style={{ padding: '4px 8px', fontSize: '0.8rem', minWidth: '145px', height: '32px' }}
                  >
                    <option value="apt">APT Consumed %</option>
                    <option value="elekha">e-Lekha Consumed %</option>
                  </select>
                  <input
                    type="text"
                    placeholder="e.g. 85"
                    value={pctSearchVal}
                    onChange={(e) => {
                      const val = e.target.value.replace(/\D/g, ''); // only digits
                      if (val.length <= 3) {
                        setPctSearchVal(val);
                        setBudgetPage(0);
                      }
                    }}
                    style={{
                      width: '60px',
                      padding: '4px 8px',
                      fontSize: '0.8rem',
                      borderRadius: '4px',
                      border: '1px solid var(--border-color)',
                      backgroundColor: 'var(--bg-input)',
                      color: 'var(--text-primary)',
                      height: '32px',
                      textAlign: 'center'
                    }}
                  />
                  <span style={{ fontSize: '0.82rem', color: '#ffffff', fontWeight: 600 }}>% or more</span>
                </div>
              </div>

              {/* Separate Bubble for Analysis & Chart */}
              <div className="filter-bubble bubble-tools">
                <div className="bubble-body" style={{ gap: '6px' }}>
                  <button
                    type="button"
                    className={`pg-btn ${isAnalysisMode ? 'active' : ''}`}
                    onClick={() => {
                      setIsAnalysisMode(!isAnalysisMode);
                      setSelectedAnalysisType('all');
                      if (isChartMode) setIsChartMode(false);
                    }}
                    style={{
                      height: '30px',
                      padding: '0 12px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '5px',
                      fontWeight: 'bold',
                      fontSize: '0.78rem',
                      borderRadius: '999px',
                      border: 'none',
                      cursor: 'pointer'
                    }}
                  >
                    <AlertTriangle size={13} /> Analysis
                  </button>

                  <button
                    type="button"
                    className={`pg-btn ${isChartMode ? 'active' : ''}`}
                    onClick={() => {
                      setIsChartMode(!isChartMode);
                      if (isAnalysisMode) setIsAnalysisMode(false);
                    }}
                    style={{
                      height: '30px',
                      padding: '0 12px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '5px',
                      fontWeight: 'bold',
                      fontSize: '0.78rem',
                      borderRadius: '999px',
                      border: 'none',
                      cursor: 'pointer'
                    }}
                  >
                    <BarChart2 size={13} /> Chart
                  </button>
                </div>
              </div>

              {/* Object Head filter (without title) */}
              <div className="filter-bubble bubble-object">
                <div className="bubble-body">
                  <select
                    value={budgetObjectHead}
                    onChange={(e) => { setBudgetObjectHead(e.target.value); setBudgetPage(0); }}
                    className="custom-select"
                    style={{ padding: '4px 10px', fontSize: '0.8rem', height: '32px', minWidth: '190px', maxWidth: '240px' }}
                  >
                    <option value="All">All Object Heads</option>
                    {availableObjectHeads.map(h => (
                      <option key={h.code} value={h.code}>
                        {h.code} - {h.title}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* View Mode Switcher: Consolidated (Grouped by Office) vs Detailed */}
              <div className="filter-bubble bubble-region">
                <div className="bubble-body" style={{ gap: '6px' }}>
                  <button
                    type="button"
                    className={`pg-btn ${budgetViewMode === 'consolidated' ? 'active' : ''}`}
                    onClick={() => {
                      setBudgetViewMode('consolidated');
                      setBudgetPage(0);
                    }}
                    style={{
                      height: '30px',
                      padding: '0 12px',
                      fontWeight: 'bold',
                      fontSize: '0.78rem',
                      borderRadius: '999px',
                      border: 'none',
                      cursor: 'pointer'
                    }}
                  >
                    Consolidated
                  </button>
                  <button
                    type="button"
                    className={`pg-btn ${budgetViewMode === 'detailed' ? 'active' : ''}`}
                    onClick={() => {
                      setBudgetViewMode('detailed');
                      setBudgetPage(0);
                    }}
                    style={{
                      height: '30px',
                      padding: '0 12px',
                      fontWeight: 'bold',
                      fontSize: '0.78rem',
                      borderRadius: '999px',
                      border: 'none',
                      cursor: 'pointer'
                    }}
                  >
                    Detailed
                  </button>
                </div>
              </div>

              {/* Report Date Bubble (placed immediately to left of Export in small, clear font) */}
              <div className="filter-bubble bubble-date">
                <div className="bubble-body" style={{ padding: '0 4px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '0.76rem', color: '#ffffff', whiteSpace: 'nowrap' }}>
                    <span style={{ opacity: 0.9, fontWeight: 500 }}>Report Date:</span>
                    <strong style={{ color: '#fef08a', letterSpacing: '0.2px', fontSize: '0.78rem' }}>
                      {formatReportDate(budgetReportDate) || '–'}
                    </strong>
                  </div>
                </div>
              </div>

              {/* Export Dropdown in Bubble Format (without title) */}
              <div
                className="filter-bubble bubble-export export-dropdown"
                onClick={(e) => e.stopPropagation()}
                style={{ position: 'relative', zIndex: exportMenuOpen ? 10000 : 5 }}
              >
                <div className="bubble-body" style={{ position: 'relative' }}>
                  <button
                    type="button"
                    className="export-trigger"
                    onClick={() => setExportMenuOpen(o => !o)}
                    disabled={activeBudgetRows.length === 0}
                    aria-haspopup="menu"
                    aria-expanded={exportMenuOpen}
                    style={{ height: '30px', padding: '0 12px', fontSize: '0.8rem', borderRadius: '999px', display: 'inline-flex', alignItems: 'center', gap: '6px' }}
                  >
                    <Download size={14} /> Export
                    <ChevronDown size={14} className={`chev ${exportMenuOpen ? 'open' : ''}`} />
                  </button>
                  {exportMenuOpen && (
                    <div className="export-menu" role="menu" style={{ display: 'flex', flexDirection: 'column', zIndex: 99999 }}>
                      <button type="button" role="menuitem" className="export-item pdf" onClick={() => { handleExportBudgetPDF(); setExportMenuOpen(false); }}>
                        <FileDown size={16} /> Export to PDF
                      </button>
                      <button type="button" role="menuitem" className="export-item excel" onClick={() => { handleExportBudgetExcel(); setExportMenuOpen(false); }}>
                        <FileSpreadsheet size={16} /> Export to Excel
                      </button>
                      <button type="button" role="menuitem" className="export-item csv" onClick={() => { handleExportBudgetCSV(); setExportMenuOpen(false); }}>
                        <FileText size={16} /> Export to CSV
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Analysis Collapsible Panel */}
            {isAnalysisMode && (
              <div
                className="analysis-panel"
                style={{
                  display: 'grid',
                  gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))',
                  gap: '1.25rem',
                  marginTop: '1rem',
                  padding: '1.25rem',
                  backgroundColor: 'rgba(0, 0, 0, 0.2)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 'var(--radius-md)'
                }}
              >
                {/* Over-Utilized card */}
                <div
                  className={`analysis-card ${selectedAnalysisType === 'over' ? 'active' : ''}`}
                  onClick={() => {
                    setSelectedAnalysisType(selectedAnalysisType === 'over' ? 'all' : 'over');
                    setBudgetPage(0);
                  }}
                  style={{
                    backgroundColor: selectedAnalysisType === 'over' ? 'rgba(239, 68, 68, 0.15)' : 'var(--bg-card)',
                    border: selectedAnalysisType === 'over' ? '2px solid var(--color-error)' : '1px solid var(--border-color)',
                    borderRadius: 'var(--radius-sm)',
                    padding: '1rem',
                    cursor: 'pointer',
                    transition: 'all 0.2s'
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                    <h4 style={{ color: 'var(--color-error)', fontWeight: 700, margin: 0 }}>Over-Utilized Units</h4>
                    <span style={{ fontSize: '0.75rem', backgroundColor: 'var(--color-error-bg)', color: 'var(--color-error)', padding: '2px 6px', borderRadius: '4px', fontWeight: 'bold' }}>
                      {analysisStats.overCount} Units
                    </span>
                  </div>
                  <p style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', margin: '0 0 10px 0' }}>
                    Units where APT Consumed is &gt; 100% of APT Allotted.
                  </p>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.8rem' }}>
                    <span>Allotted: <strong>{formatINR(analysisStats.overAllotted)}</strong></span>
                    <span>Consumed: <strong>{formatINR(analysisStats.overConsumed)}</strong></span>
                  </div>
                </div>

                {/* Under-Utilized card */}
                <div
                  className={`analysis-card ${selectedAnalysisType === 'under' ? 'active' : ''}`}
                  onClick={() => {
                    setSelectedAnalysisType(selectedAnalysisType === 'under' ? 'all' : 'under');
                    setBudgetPage(0);
                  }}
                  style={{
                    backgroundColor: selectedAnalysisType === 'under' ? 'rgba(249, 115, 22, 0.15)' : 'var(--bg-card)',
                    border: selectedAnalysisType === 'under' ? '2px solid var(--color-warning)' : '1px solid var(--border-color)',
                    borderRadius: 'var(--radius-sm)',
                    padding: '1rem',
                    cursor: 'pointer',
                    transition: 'all 0.2s'
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                    <h4 style={{ color: 'var(--color-warning)', fontWeight: 700, margin: 0 }}>Not Utilized (0% - 20%)</h4>
                    <span style={{ fontSize: '0.75rem', backgroundColor: 'var(--color-warning-bg)', color: 'var(--color-warning)', padding: '2px 6px', borderRadius: '4px', fontWeight: 'bold' }}>
                      {analysisStats.underCount} Units
                    </span>
                  </div>
                  <p style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', margin: '0 0 10px 0' }}>
                    Units where utilization is between 0% and 20% of allotment.
                  </p>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.8rem' }}>
                    <span>Allotted: <strong>{formatINR(analysisStats.underAllotted)}</strong></span>
                    <span>Consumed: <strong>{formatINR(analysisStats.underConsumed)}</strong></span>
                  </div>
                </div>

                {/* Consumed without Allotment card */}
                <div
                  className={`analysis-card ${selectedAnalysisType === 'no_allotment' ? 'active' : ''}`}
                  onClick={() => {
                    setSelectedAnalysisType(selectedAnalysisType === 'no_allotment' ? 'all' : 'no_allotment');
                    setBudgetPage(0);
                  }}
                  style={{
                    backgroundColor: selectedAnalysisType === 'no_allotment' ? 'rgba(59, 130, 246, 0.15)' : 'var(--bg-card)',
                    border: selectedAnalysisType === 'no_allotment' ? '2px solid var(--color-info)' : '1px solid var(--border-color)',
                    borderRadius: 'var(--radius-sm)',
                    padding: '1rem',
                    cursor: 'pointer',
                    transition: 'all 0.2s'
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                    <h4 style={{ color: 'var(--color-info)', fontWeight: 700, margin: 0 }}>Consumed Without Allotment</h4>
                    <span style={{ fontSize: '0.75rem', backgroundColor: 'var(--color-info-bg)', color: 'var(--color-info)', padding: '2px 6px', borderRadius: '4px', fontWeight: 'bold' }}>
                      {analysisStats.noAllotCount} Units
                    </span>
                  </div>
                  <p style={{ fontSize: '0.8rem', color: 'var(--text-secondary)', margin: '0 0 10px 0' }}>
                    Units where e-Lekha expenditure exists without any budget allotment.
                  </p>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '0.8rem' }}>
                    <span>e-Lekha Consumed: <strong>{formatINR(analysisStats.noAllotConsumed)}</strong></span>
                  </div>
                </div>
              </div>
            )}

            {/* Chart Collapsible Panel */}
            {isChartMode && budgetChartData.length > 0 && (
              <div
                className="chart-panel"
                style={{
                  backgroundColor: 'rgba(0, 0, 0, 0.2)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 'var(--radius-md)',
                  padding: '1.5rem',
                  marginTop: '1rem'
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.25rem', flexWrap: 'wrap', gap: '1rem' }}>
                  <div style={{ display: 'flex', gap: '1rem', alignItems: 'center', flexWrap: 'wrap' }}>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Group By</label>
                      <select
                        className="custom-select"
                        value={selectedChartGroupBy}
                        onChange={(e) => {
                          setSelectedChartGroupBy(e.target.value);
                          if (e.target.value === 'status') {
                            setSelectedChartType('pie'); // default status to pie
                          }
                        }}
                        style={{ height: '32px', minWidth: '120px', padding: '2px 8px', fontSize: '0.8rem' }}
                      >
                        <option value="region">Region</option>
                        <option value="status">Status</option>
                        <option value="hoa">HOA Code (Top 10)</option>
                      </select>
                    </div>

                    {selectedChartGroupBy !== 'status' && (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Metric</label>
                        <select
                          className="custom-select"
                          value={selectedChartMetric}
                          onChange={(e) => setSelectedChartMetric(e.target.value)}
                          style={{ height: '32px', minWidth: '180px', padding: '2px 8px', fontSize: '0.8rem' }}
                        >
                          <option value="consumed">APT Consumed vs Allotted</option>
                          <option value="alloted">APT Allotted Only</option>
                          <option value="elekha">e-Lekha Consumed Only</option>
                        </select>
                      </div>
                    )}
                  </div>

                  <div style={{ display: 'flex', gap: '8px', alignSelf: 'flex-end' }}>
                    {['pie', 'bar', 'line'].map(t => (
                      <button
                        key={t}
                        onClick={() => setSelectedChartType(t)}
                        className={`pg-btn ${selectedChartType === t ? 'active' : ''}`}
                        style={{
                          height: '30px',
                          padding: '0 12px',
                          fontSize: '0.8rem',
                          backgroundColor: selectedChartType === t ? 'var(--color-primary)' : 'var(--bg-input)'
                        }}
                      >
                        {t.toUpperCase()} CHART
                      </button>
                    ))}
                  </div>
                </div>

                {selectedChartType === 'pie' ? (
                  <SVGPieChart
                    data={budgetChartData}
                    colors={['#c9a227', '#1f6f5c', '#a97e1f', '#4c7ea8', '#8a6d2f', '#2f9e6b', '#b08d3e', '#5c8ca0', '#d99a3d', '#6f8f7c']}
                  />
                ) : selectedChartType === 'bar' ? (
                  <SVGBarChart
                    data={budgetChartData}
                    colors={['#c9a227', '#1f6f5c']}
                  />
                ) : (
                  <SVGLineChart
                    data={budgetChartData}
                    colors={['#c9a227', '#1f6f5c']}
                  />
                )}
                {selectedChartType !== 'pie' && selectedChartGroupBy !== 'status' && selectedChartMetric === 'consumed' && (
                  <div style={{ display: 'flex', justifyContent: 'center', gap: '20px', marginTop: '15px', fontSize: '0.85rem' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <span style={{ display: 'inline-block', width: '12px', height: '12px', backgroundColor: '#c9a227', borderRadius: '2px' }}></span>
                      <span>APT Consumed</span>
                    </div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <span style={{ display: 'inline-block', width: '12px', height: '12px', backgroundColor: '#1f6f5c', borderRadius: '2px' }}></span>
                      <span>APT Allotted</span>
                    </div>
                  </div>
                )}
              </div>
            )}

            <div style={{ marginTop: '0.75rem' }}></div>

            <TopScrollbar targetRef={budgetTableWrapperRef} />
            <div ref={budgetTableWrapperRef} className="table-wrapper top-scrollbar" style={{ maxHeight: '144vh', overflowY: 'auto', overflowX: 'auto', position: 'relative' }}>
              {budgetViewMode === 'consolidated' ? (
                <table className="premium-table">
                  <thead>
                    <tr>
                      <th>
                        <ColumnHeaderFilter
                          title="Office ID"
                          columnName="Office ID"
                          allValues={getFilteredDataForColumn('Office ID').map(d => d['Office ID'])}
                          selectedFilters={budgetColumnFilters['Office ID']}
                          onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="Name of Unit (HO/Division)"
                          columnName="Name of Unit (HO/Division)"
                          allValues={getFilteredDataForColumn('Name of Unit (HO/Division)').map(d => d['Name of Unit (HO/Division)'])}
                          selectedFilters={budgetColumnFilters['Name of Unit (HO/Division)']}
                          onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="Region"
                          columnName="Region"
                          allValues={getFilteredDataForColumn('Region').map(d => d.Region)}
                          selectedFilters={budgetColumnFilters.Region}
                          onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th className="text-right">APT Alloted</th>
                      <th className="text-right">APT Consumed</th>
                      <th className="text-right">e-Lekha Consumed</th>
                      <th className="text-right">Diff. (APT - e-Lekha)</th>
                      <th className="text-right">Balance</th>
                      <th className="text-right">APT Consumed %</th>
                      <th className="text-right">e-Lekha Consumed %</th>
                    </tr>
                  </thead>
                  <tbody>
                    {consolidatedBudgetData.length === 0 ? (
                      <tr>
                        <td colSpan={10} className="text-center" style={{ padding: '3rem', color: 'var(--text-secondary)' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '8px' }}>
                            <AlertCircle size={24} style={{ color: 'var(--color-warning)' }} />
                            <span style={{ fontWeight: 600 }}>{isBudgetLoading ? 'Loading consolidated budget records...' : 'No budget records matching the active filters.'}</span>
                          </div>
                        </td>
                      </tr>
                    ) : (
                      paginatedBudgetData.map((officeRow) => {
                        const pct = officeRow['APT Consumed %'] || 0;
                        let statusColor = 'inherit';
                        if (pct > 100) statusColor = 'var(--color-error)';
                        else if (pct >= 85) statusColor = 'var(--color-warning)';

                        const isOfficeExpanded = !!expandedBudgetOffices[officeRow.officeKey];

                        return (
                          <React.Fragment key={officeRow.officeKey}>
                            <tr
                              onClick={() => setExpandedBudgetOffices(prev => ({ ...prev, [officeRow.officeKey]: !isOfficeExpanded }))}
                              style={{ cursor: 'pointer' }}
                              title="Click to expand HOAs for this office"
                            >
                              <td>
                                <button
                                  type="button"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setExpandedBudgetOffices(prev => ({ ...prev, [officeRow.officeKey]: !isOfficeExpanded }));
                                  }}
                                  className="expand-btn"
                                  title="Expand office HOAs"
                                >
                                  {isOfficeExpanded ? '−' : '+'}
                                </button>
                                <code>{officeRow['Office ID'] || '–'}</code>
                              </td>
                              <td>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                                  <strong>{officeRow['Name of Unit (HO/Division)'] || '–'}</strong>
                                  <span style={{ fontSize: '0.72rem', padding: '1px 7px', borderRadius: '999px', backgroundColor: 'rgba(201, 162, 39, 0.14)', color: 'var(--color-primary)', fontWeight: 600 }}>
                                    {officeRow.hoaCount} {officeRow.hoaCount === 1 ? 'HOA' : 'HOAs'}
                                  </span>
                                </div>
                              </td>
                              <td>{officeRow['Region'] || '–'}</td>
                              <td className="text-right">{formatTableValue(officeRow['APT Alloted'])}</td>
                              <td className="text-right" style={{ fontWeight: 500 }}>{formatTableValue(officeRow['APT Consumed'])}</td>
                              <td className="text-right" style={{ fontWeight: 500, color: 'var(--color-primary)' }}>{formatTableValue(officeRow['e-lekha Consumed'])}</td>
                              <td className="text-right" style={{ color: officeRow['Diff. (APT - e-Lekha)'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                                {formatTableValue(officeRow['Diff. (APT - e-Lekha)'])}
                              </td>
                              <td className="text-right" style={{ fontWeight: 500, color: officeRow['Balance'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                                {formatTableValue(officeRow['Balance'])}
                              </td>
                              <td className="text-right" style={{ fontWeight: 600, color: statusColor }}>
                                {officeRow['APT Consumed %'].toFixed(2)}%
                              </td>
                              <td className="text-right" style={{ fontWeight: 600 }}>
                                {officeRow['e-Lekha Consumed %'].toFixed(2)}%
                              </td>
                            </tr>
                            {isOfficeExpanded && (
                              <tr className="expanded-row">
                                <td colSpan={10}>
                                  <div className="expanded-content">
                                    <h4>{officeRow['Name of Unit (HO/Division)']} — HOA Breakdown ({officeRow.items.length} heads)</h4>
                                    <table className="expanded-table">
                                      <thead>
                                        <tr>
                                          <th>HOA</th>
                                          <th>Description</th>
                                          <th className="text-right">APT Alloted</th>
                                          <th className="text-right">APT Consumed</th>
                                          <th className="text-right">e-Lekha Consumed</th>
                                          <th className="text-right">Diff.</th>
                                          <th className="text-right">Balance</th>
                                          <th className="text-right">APT %</th>
                                          <th className="text-right">e-Lekha %</th>
                                        </tr>
                                      </thead>
                                      <tbody>
                                        {officeRow.items.map((hoaRow) => {
                                          const hoaKey = `${hoaRow['Office ID']}_${hoaRow['HOA']}`;
                                          const isHoaExpanded = !!expandedBudgetRows[hoaKey];
                                          const txnCount = hoaRow.elekhaTxnCount || 0;
                                          const txnCacheKey = `budget_${String(hoaRow['Name of Unit (HO/Division)'] || '').trim().toLowerCase()}_${String(hoaRow['HOA'] || '').trim().toLowerCase()}`;
                                          const txnEntry = elekhaTxnCache[txnCacheKey];
                                          const hoaPct = hoaRow['APT Consumed %'] || 0;
                                          const hoaStatusColor = hoaPct > 100 ? 'var(--color-error)' : hoaPct >= 85 ? 'var(--color-warning)' : 'inherit';

                                          return (
                                            <React.Fragment key={hoaKey}>
                                              <tr>
                                                <td style={{ whiteSpace: 'nowrap' }}>
                                                  {txnCount > 0 ? (
                                                    <button
                                                      type="button"
                                                      onClick={() => {
                                                        const nextState = !isHoaExpanded;
                                                        setExpandedBudgetRows(prev => ({ ...prev, [hoaKey]: nextState }));
                                                        if (nextState) {
                                                          fetchBudgetRowTxns(hoaRow['Name of Unit (HO/Division)'], hoaRow['HOA']);
                                                        }
                                                      }}
                                                      className="expand-btn"
                                                      title={`Load ${txnCount} e-Lekha transactions`}
                                                    >
                                                      {isHoaExpanded ? '−' : '+'}
                                                    </button>
                                                  ) : (
                                                    <span style={{ display: 'inline-block', width: '30px' }}></span>
                                                  )}
                                                  <code>{hoaRow['HOA'] || '–'}</code>
                                                </td>
                                                <td style={{ maxWidth: '240px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={hoaRow.Description}>
                                                  {hoaRow.Description || '–'}
                                                </td>
                                                <td className="text-right">{formatTableValue(hoaRow['APT Alloted'])}</td>
                                                <td className="text-right">{formatTableValue(hoaRow['APT Consumed'])}</td>
                                                <td className="text-right" style={{ color: 'var(--color-primary)', fontWeight: 500 }}>{formatTableValue(hoaRow['e-lekha Consumed'])}</td>
                                                <td className="text-right" style={{ color: hoaRow['Diff. (APT - e-Lekha)'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                                                  {formatTableValue(hoaRow['Diff. (APT - e-Lekha)'])}
                                                </td>
                                                <td className="text-right" style={{ color: hoaRow['Balance'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                                                  {formatTableValue(hoaRow['Balance'])}
                                                </td>
                                                <td className="text-right" style={{ fontWeight: 600, color: hoaStatusColor }}>
                                                  {typeof hoaRow['APT Consumed %'] === 'number' ? (hoaRow['APT Consumed %'].toFixed(2) + '%') : hoaRow['APT Consumed %']}
                                                </td>
                                                <td className="text-right" style={{ fontWeight: 600 }}>
                                                  {typeof hoaRow['e-Lekha Consumed %'] === 'number' ? (hoaRow['e-Lekha Consumed %'].toFixed(2) + '%') : hoaRow['e-Lekha Consumed %']}
                                                </td>
                                              </tr>
                                              {isHoaExpanded && (
                                                <tr className="expanded-row">
                                                  <td colSpan={9}>
                                                    <div className="expanded-content" style={{ marginLeft: '1rem' }}>
                                                      <h4>e-Lekha Transactions ({txnCount} total{txnEntry?.loaded && txnEntry.rows.length < txnCount ? `, showing first ${txnEntry.rows.length}` : ''})</h4>
                                                      {txnEntry?.loading ? (
                                                        <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--text-secondary)' }}>Loading transactions from server...</div>
                                                      ) : txnEntry?.error ? (
                                                        <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--color-error)' }}>{txnEntry.error}</div>
                                                      ) : (
                                                        <table className="expanded-table">
                                                          <thead>
                                                            <tr>
                                                              <th>TE No.</th>
                                                              <th>Txn Date</th>
                                                              <th>Month</th>
                                                              <th>Description</th>
                                                              <th className="text-right">Receipt (Rs.)</th>
                                                              <th className="text-right">Payment (Rs.)</th>
                                                              <th>Remark</th>
                                                            </tr>
                                                          </thead>
                                                          <tbody>
                                                            {(txnEntry?.rows || []).map((txn, tIdx) => (
                                                              <tr key={tIdx}>
                                                                <td>{txn['TE Number'] || '–'}</td>
                                                                <td>{txn['Txn Date'] || '–'}</td>
                                                                <td>{txn['Month'] || '–'}</td>
                                                                <td>{txn['Description'] || '–'}</td>
                                                                <td className="text-right" style={{ color: parseNumber(txn['Receipt (Rs.)']) > 0 ? 'var(--color-success)' : 'inherit', fontWeight: 600 }}>
                                                                  {txn['Receipt (Rs.)'] || '–'}
                                                                </td>
                                                                <td className="text-right" style={{ color: parseNumber(txn['Payment (Rs.)']) > 0 ? 'var(--color-warning)' : 'inherit', fontWeight: 600 }}>
                                                                  {txn['Payment (Rs.)'] || '–'}
                                                                </td>
                                                                <td>{txn['Remark'] || '–'}</td>
                                                              </tr>
                                                            ))}
                                                          </tbody>
                                                        </table>
                                                      )}
                                                    </div>
                                                  </td>
                                                </tr>
                                              )}
                                            </React.Fragment>
                                          );
                                        })}
                                      </tbody>
                                    </table>
                                  </div>
                                </td>
                              </tr>
                            )}
                          </React.Fragment>
                        );
                      })
                    )}
                  </tbody>
                </table>
              ) : (
              <table className="premium-table">
                <thead>
                  <tr>
                    <th>
                      <ColumnHeaderFilter
                        title="Office ID"
                        columnName="Office ID"
                        allValues={getFilteredDataForColumn('Office ID').map(d => d['Office ID'])}
                        selectedFilters={budgetColumnFilters['Office ID']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th>
                      <ColumnHeaderFilter
                        title="Name of Unit (HO/Division)"
                        columnName="Name of Unit (HO/Division)"
                        allValues={getFilteredDataForColumn('Name of Unit (HO/Division)').map(d => d['Name of Unit (HO/Division)'])}
                        selectedFilters={budgetColumnFilters['Name of Unit (HO/Division)']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th>
                      <ColumnHeaderFilter
                        title="Region"
                        columnName="Region"
                        allValues={getFilteredDataForColumn('Region').map(d => d.Region)}
                        selectedFilters={budgetColumnFilters.Region}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th>
                      <ColumnHeaderFilter
                        title="HOA"
                        columnName="HOA"
                        allValues={getFilteredDataForColumn('HOA').map(d => d.HOA)}
                        selectedFilters={budgetColumnFilters.HOA}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th>
                      <ColumnHeaderFilter
                        title="Description"
                        columnName="Description"
                        allValues={getFilteredDataForColumn('Description').map(d => d.Description)}
                        selectedFilters={budgetColumnFilters.Description}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="APT Alloted"
                        columnName="APT Alloted"
                        allValues={getFilteredDataForColumn('APT Alloted').map(d => String(d['APT Alloted'] || 0))}
                        selectedFilters={budgetColumnFilters['APT Alloted']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="APT Consumed"
                        columnName="APT Consumed"
                        allValues={getFilteredDataForColumn('APT Consumed').map(d => String(d['APT Consumed'] || 0))}
                        selectedFilters={budgetColumnFilters['APT Consumed']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="e-Lekha Consumed"
                        columnName="e-lekha Consumed"
                        allValues={getFilteredDataForColumn('e-lekha Consumed').map(d => String(d['e-lekha Consumed'] || 0))}
                        selectedFilters={budgetColumnFilters['e-lekha Consumed']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="Diff. (APT - e-Lekha)"
                        columnName="Diff. (APT - e-Lekha)"
                        allValues={getFilteredDataForColumn('Diff. (APT - e-Lekha)').map(d => String(d['Diff. (APT - e-Lekha)'] || 0))}
                        selectedFilters={budgetColumnFilters['Diff. (APT - e-Lekha)']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="Balance"
                        columnName="Balance"
                        allValues={getFilteredDataForColumn('Balance').map(d => String(d['Balance'] || 0))}
                        selectedFilters={budgetColumnFilters['Balance']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="APT Consumed %"
                        columnName="APT Consumed %"
                        allValues={getFilteredDataForColumn('APT Consumed %').map(d => typeof d['APT Consumed %'] === 'number' ? d['APT Consumed %'].toFixed(2) : String(d['APT Consumed %']))}
                        selectedFilters={budgetColumnFilters['APT Consumed %']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                    <th className="text-right">
                      <ColumnHeaderFilter
                        title="e-Lekha Consumed %"
                        columnName="e-Lekha Consumed %"
                        allValues={getFilteredDataForColumn('e-Lekha Consumed %').map(d => typeof d['e-Lekha Consumed %'] === 'number' ? d['e-Lekha Consumed %'].toFixed(2) : String(d['e-Lekha Consumed %']))}
                        selectedFilters={budgetColumnFilters['e-Lekha Consumed %']}
                        onChange={(col, val) => setBudgetColumnFilters(prev => ({ ...prev, [col]: val }))}
                      />
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {filteredBudgetData.length === 0 ? (
                    <tr>
                      <td colSpan={12} className="text-center" style={{ padding: '3rem', color: 'var(--text-secondary)' }}>
                        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '8px' }}>
                          <AlertCircle size={24} style={{ color: 'var(--color-warning)' }} />
                          <span style={{ fontWeight: 600 }}>{isBudgetLoading ? 'Loading budget records...' : 'No budget records matching the active filters.'}</span>
                        </div>
                      </td>
                    </tr>
                  ) : (
                    paginatedBudgetData.map((row) => {
                      const pct = row['APT Consumed %'] || 0;
                      let statusColor = 'inherit';
                      if (pct > 100) {
                        statusColor = 'var(--color-error)';
                      } else if (pct >= 85) {
                        statusColor = 'var(--color-warning)';
                      }

                      const rowKey = `${row['Office ID']}_${row['HOA']}`;
                      const isExpanded = !!expandedBudgetRows[rowKey];
                      const txnCount = row.elekhaTxnCount || 0;
                      const txnCacheKey = `budget_${String(row['Name of Unit (HO/Division)'] || '').trim().toLowerCase()}_${String(row['HOA'] || '').trim().toLowerCase()}`;
                      const txnEntry = elekhaTxnCache[txnCacheKey];

                      return (
                        <React.Fragment key={rowKey}>
                          <tr>
                            <td>
                              {txnCount > 0 ? (
                                <button
                                  type="button"
                                  onClick={() => {
                                    const nextState = !isExpanded;
                                    setExpandedBudgetRows(prev => ({ ...prev, [rowKey]: nextState }));
                                    if (nextState) {
                                      fetchBudgetRowTxns(row['Name of Unit (HO/Division)'], row['HOA']);
                                    }
                                  }}
                                  className="expand-btn"
                                  title={`Load ${txnCount} e-Lekha transactions`}
                                >
                                  {isExpanded ? '−' : '+'}
                                </button>
                              ) : (
                                <span style={{ display: 'inline-block', width: '30px' }}></span>
                              )}
                              <code>{row['Office ID'] || '–'}</code>
                            </td>
                            <td><strong>{row['Name of Unit (HO/Division)'] || '–'}</strong></td>
                            <td>{row['Region'] || '–'}</td>
                            <td><code>{row['HOA'] || '–'}</code></td>
                            <td style={{ maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={row.Description}>
                              {row.Description || '–'}
                            </td>
                            <td className="text-right">{formatTableValue(row['APT Alloted'])}</td>
                            <td className="text-right" style={{ fontWeight: 500 }}>{formatTableValue(row['APT Consumed'])}</td>
                            <td className="text-right" style={{ fontWeight: 500, color: 'var(--color-primary)' }}>{formatTableValue(row['e-lekha Consumed'])}</td>
                            <td className="text-right" style={{ color: row['Diff. (APT - e-Lekha)'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                              {formatTableValue(row['Diff. (APT - e-Lekha)'])}
                            </td>
                            <td className="text-right" style={{ fontWeight: 500, color: row['Balance'] < 0 ? 'var(--color-error)' : 'inherit' }}>
                              {formatTableValue(row['Balance'])}
                            </td>
                            <td className="text-right" style={{ fontWeight: 600, color: statusColor }}>
                              {typeof row['APT Consumed %'] === 'number' ? (row['APT Consumed %'].toFixed(2) + '%') : row['APT Consumed %']}
                            </td>
                            <td className="text-right" style={{ fontWeight: 600 }}>
                              {typeof row['e-Lekha Consumed %'] === 'number' ? (row['e-Lekha Consumed %'].toFixed(2) + '%') : row['e-Lekha Consumed %']}
                            </td>
                          </tr>
                          {isExpanded && (
                            <tr className="expanded-row">
                              <td colSpan={12}>
                                <div className="expanded-content">
                                  <h4>e-Lekha Transactions Breakdown ({txnCount} total{txnEntry?.loaded && txnEntry.rows.length < txnCount ? `, showing first ${txnEntry.rows.length}` : ''})</h4>
                                  {txnEntry?.loading ? (
                                    <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--text-secondary)' }}>Loading transactions from server...</div>
                                  ) : txnEntry?.error ? (
                                    <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--color-error)' }}>{txnEntry.error}</div>
                                  ) : (
                                  <table className="expanded-table">
                                    <thead>
                                      <tr>
                                        <th>TE No.</th>
                                        <th>Txn Date</th>
                                        <th>Month</th>
                                        <th>Description</th>
                                        <th className="text-right">Receipt Amount (Rs.)</th>
                                        <th className="text-right">Payment Amount (Rs.)</th>
                                        <th>Remark</th>
                                      </tr>
                                    </thead>
                                    <tbody>
                                      {(txnEntry?.rows || []).map((txn, tIdx) => (
                                        <tr key={tIdx}>
                                          <td>{txn['TE Number'] || '–'}</td>
                                          <td>{txn['Txn Date'] || '–'}</td>
                                          <td>{txn['Month'] || '–'}</td>
                                          <td>{txn['Description'] || '–'}</td>
                                          <td className="text-right" style={{ color: parseNumber(txn['Receipt (Rs.)']) > 0 ? 'var(--color-success)' : 'inherit', fontWeight: 600 }}>
                                            {txn['Receipt (Rs.)'] || '–'}
                                          </td>
                                          <td className="text-right" style={{ color: parseNumber(txn['Payment (Rs.)']) > 0 ? 'var(--color-warning)' : 'inherit', fontWeight: 600 }}>
                                            {txn['Payment (Rs.)'] || '–'}
                                          </td>
                                          <td>{txn['Remark'] || '–'}</td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                  )}
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })
                  )}
                </tbody>
              </table>
              )}
            </div>

            {/* Pagination and Exports */}
            {activeBudgetRows.length > 0 && (
              <div className="pagination-controls" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div></div>

                <div style={{ display: 'flex', gap: '1rem', alignItems: 'center' }}>
                  <div className="pagination-info">
                    Showing <strong>{budgetPage * budgetRowsPerPage + 1}</strong> to <strong>{Math.min((budgetPage + 1) * budgetRowsPerPage, activeBudgetRows.length)}</strong> of <strong>{activeBudgetRows.length}</strong> {budgetViewMode === 'consolidated' ? 'offices' : 'records'}
                  </div>
                  <select
                    className="custom-select"
                    value={budgetRowsPerPage}
                    onChange={(e) => {
                      setBudgetRowsPerPage(parseInt(e.target.value, 10));
                      setBudgetPage(0);
                    }}
                    style={{ padding: '0.4rem 2rem 0.4rem 1rem', minWidth: '80px' }}
                  >
                    <option value="25">25 rows</option>
                    <option value="50">50 rows</option>
                    <option value="100">100 rows</option>
                  </select>

                  <div className="pagination-buttons" style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                    <button
                      className="pg-btn"
                      disabled={budgetPage === 0}
                      onClick={() => setBudgetPage(prev => Math.max(prev - 1, 0))}
                    >
                      <ChevronLeft size={16} /> Prev
                    </button>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <span style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>Page:</span>
                      <input
                        type="text"
                        className="custom-input"
                        value={budgetPageInput}
                        onChange={(e) => {
                          const val = e.target.value.replace(/\D/g, ''); // only digits
                          setBudgetPageInput(val);
                          if (val) {
                            const pNum = parseInt(val, 10) - 1;
                            const maxPage = Math.ceil(activeBudgetRows.length / budgetRowsPerPage) - 1;
                            if (pNum >= 0 && pNum <= maxPage) {
                              setBudgetPage(pNum);
                            }
                          }
                        }}
                        style={{
                          width: '45px',
                          padding: '4px 6px',
                          borderRadius: '4px',
                          border: '1px solid var(--border-color)',
                          backgroundColor: 'var(--bg-input)',
                          color: 'var(--text-primary)',
                          height: '30px',
                          textAlign: 'center',
                          fontSize: '0.85rem'
                        }}
                      />
                      <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>/ {Math.ceil(activeBudgetRows.length / budgetRowsPerPage)}</span>
                    </div>

                    <button
                      className="pg-btn"
                      disabled={(budgetPage + 1) * budgetRowsPerPage >= activeBudgetRows.length}
                      onClick={() => setBudgetPage(prev => prev + 1)}
                    >
                      Next <ChevronRight size={16} />
                    </button>
                  </div>
                </div>
              </div>
            )}
          </>
        )}

        {/* Tab 2: e-Lekha transactions list view (Consolidated Month+HO+Division+HOA by default, Detailed server-paginated) */}
        {activeTab === 'elekha' && (
          <>
            {(isElekhaLoading || elekhaDetailedLoading) && (
              <div style={{ padding: '0.85rem 1rem', marginBottom: '0.75rem', borderRadius: 'var(--radius-md)', backgroundColor: 'rgba(201, 162, 39, 0.08)', border: '1px solid rgba(201, 162, 39, 0.25)', color: 'var(--text-primary)', fontSize: '0.88rem', display: 'flex', alignItems: 'center', gap: '10px' }}>
                <RefreshCw size={15} className="spin" /> {elekhaViewMode === 'consolidated' ? 'Loading consolidated e-Lekha summary...' : 'Fetching paginated transactions from server...'}
              </div>
            )}

            <div className="card-title-row elekha-title-row" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '1rem' }}>
              <div>
                <h2>e-Lekha {elekhaViewMode === 'consolidated' ? 'Consolidated Summary' : 'Transactions Table'}</h2>
                <div style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>
                  {elekhaViewMode === 'consolidated' ? (
                    <>Loaded <strong>{filteredElekhaData.length}</strong> consolidated groups (Month + HO + Division + HOA)</>
                  ) : (
                    <>Found <strong>{elekhaDetailedTotal.toLocaleString()}</strong> matching transactions (server-side paginated)</>
                  )}
                </div>
              </div>

              <div className="elekha-inline-stats">
                <div className="inline-stat">
                  <span className="inline-stat-label">No. of HOA</span>
                  <span className="inline-stat-value">{elekhaKpis.numHoas}</span>
                </div>
                <div className="inline-stat-divider"></div>
                <div className="inline-stat">
                  <span className="inline-stat-label">No. of HO</span>
                  <span className="inline-stat-value">{elekhaKpis.numHos}</span>
                </div>
                <div className="inline-stat-divider"></div>
                <div className="inline-stat">
                  <span className="inline-stat-label">No. of Division</span>
                  <span className="inline-stat-value">{elekhaKpis.numDivs}</span>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '0.65rem', flexWrap: 'wrap' }}>
                <div style={{ display: 'inline-flex', gap: '4px', padding: '3px', borderRadius: '999px', backgroundColor: 'var(--bg-input)', border: '1px solid var(--border-color)' }}>
                  <button
                    type="button"
                    className={`pg-btn ${elekhaViewMode === 'consolidated' ? 'active' : ''}`}
                    onClick={() => {
                      setElekhaViewMode('consolidated');
                      setElekhaPage(0);
                    }}
                    style={{ height: '30px', padding: '0 12px', fontSize: '0.78rem', borderRadius: '999px', border: 'none' }}
                  >
                    Consolidated
                  </button>
                  <button
                    type="button"
                    className={`pg-btn ${elekhaViewMode === 'detailed' ? 'active' : ''}`}
                    onClick={() => {
                      setElekhaViewMode('detailed');
                      setElekhaPage(0);
                    }}
                    style={{ height: '30px', padding: '0 12px', fontSize: '0.78rem', borderRadius: '999px', border: 'none' }}
                  >
                    Detailed
                  </button>
                </div>

                <div className="export-dropdown" onClick={(e) => e.stopPropagation()}>
                  <button
                    type="button"
                    className="export-trigger"
                    onClick={() => setElekhaExportMenuOpen(o => !o)}
                    disabled={elekhaViewMode === 'consolidated' ? filteredElekhaData.length === 0 : elekhaDetailedTotal === 0}
                    style={{ height: '36px', padding: '0 14px', fontSize: '0.85rem' }}
                  >
                    <Download size={14} /> Export
                    <ChevronDown size={14} className={`chev ${elekhaExportMenuOpen ? 'open' : ''}`} />
                  </button>
                  {elekhaExportMenuOpen && (
                    <div className="export-menu" role="menu">
                      <button type="button" role="menuitem" className="export-item pdf" onClick={() => { handleExportElekhaPDF(); setElekhaExportMenuOpen(false); }}>
                        <FileDown size={16} /> Export to PDF
                      </button>
                      <button type="button" role="menuitem" className="export-item excel" onClick={() => { handleExportElekhaExcel(); setElekhaExportMenuOpen(false); }}>
                        <FileSpreadsheet size={16} /> Export to Excel
                      </button>
                      <button type="button" role="menuitem" className="export-item csv" onClick={() => { handleExportElekhaCSV(); setElekhaExportMenuOpen(false); }}>
                        <FileText size={16} /> Export to CSV
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Server-side filter bar when in Detailed mode */}
            {elekhaViewMode === 'detailed' && (
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.65rem', alignItems: 'center', marginBottom: '0.9rem', padding: '0.75rem 1rem', borderRadius: 'var(--radius-md)', backgroundColor: 'rgba(0,0,0,0.16)', border: '1px solid var(--border-color)' }}>
                <select
                  className="custom-select"
                  value={elekhaDetailMonth}
                  onChange={(e) => { setElekhaDetailMonth(e.target.value); setElekhaPage(0); }}
                  style={{ height: '34px', fontSize: '0.82rem' }}
                >
                  <option value="All">All Months</option>
                  {elekhaDetailFilterOptions.months.map(m => <option key={m} value={m}>{m}</option>)}
                </select>
                <select
                  className="custom-select"
                  value={filterRegion}
                  onChange={(e) => { setFilterRegion(e.target.value); setElekhaPage(0); }}
                  style={{ height: '34px', fontSize: '0.82rem' }}
                >
                  <option value="All">All Regions</option>
                  {elekhaDetailFilterOptions.regions.map(r => <option key={r} value={r}>{r}</option>)}
                </select>
                <select
                  className="custom-select"
                  value={elekhaDetailHo}
                  onChange={(e) => { setElekhaDetailHo(e.target.value); setElekhaPage(0); }}
                  style={{ height: '34px', fontSize: '0.82rem', maxWidth: '200px' }}
                >
                  <option value="All">All HOs</option>
                  {elekhaDetailFilterOptions.hos.map(h => <option key={h} value={h}>{h}</option>)}
                </select>
                <select
                  className="custom-select"
                  value={elekhaDetailDivision}
                  onChange={(e) => { setElekhaDetailDivision(e.target.value); setElekhaPage(0); }}
                  style={{ height: '34px', fontSize: '0.82rem', maxWidth: '200px' }}
                >
                  <option value="All">All Divisions</option>
                  {elekhaDetailFilterOptions.divisions.map(d => <option key={d} value={d}>{d}</option>)}
                </select>
                <input
                  type="text"
                  placeholder="DDO Code..."
                  className="custom-input"
                  value={filterDdoCode}
                  onChange={(e) => { setFilterDdoCode(e.target.value); setElekhaPage(0); }}
                  style={{ width: '120px', height: '34px', fontSize: '0.82rem', padding: '4px 10px' }}
                />
                <input
                  type="text"
                  placeholder="HOA Code..."
                  className="custom-input"
                  value={filterHoa}
                  onChange={(e) => { setFilterHoa(e.target.value); setElekhaPage(0); }}
                  style={{ width: '150px', height: '34px', fontSize: '0.82rem', padding: '4px 10px' }}
                />
                {(elekhaDetailMonth !== 'All' || filterRegion !== 'All' || elekhaDetailHo !== 'All' || elekhaDetailDivision !== 'All' || filterDdoCode || filterHoa || elekhaSearch) && (
                  <button
                    type="button"
                    className="pg-btn"
                    onClick={() => {
                      setElekhaDetailMonth('All');
                      setFilterRegion('All');
                      setElekhaDetailHo('All');
                      setElekhaDetailDivision('All');
                      setFilterDdoCode('');
                      setFilterHoa('');
                      setElekhaSearch('');
                      setElekhaPage(0);
                    }}
                    style={{ height: '34px', fontSize: '0.8rem' }}
                  >
                    Clear Filters
                  </button>
                )}
              </div>
            )}

            <TopScrollbar targetRef={elekhaTableWrapperRef} />
            <div ref={elekhaTableWrapperRef} className="table-wrapper top-scrollbar" style={{ maxHeight: '144vh', overflowY: 'auto', overflowX: 'auto', position: 'relative' }}>
              {elekhaViewMode === 'consolidated' ? (
                <table className="premium-table">
                  <thead>
                    <tr>
                      <th>
                        <ColumnHeaderFilter
                          title="Month"
                          columnName="Month"
                          allValues={getFilteredElekhaDataForColumn('Month').map(d => d.Month)}
                          selectedFilters={elekhaColumnFilters.Month}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="Region"
                          columnName="Region"
                          allValues={getFilteredElekhaDataForColumn('Region').map(d => d.Region)}
                          selectedFilters={elekhaColumnFilters.Region}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="DDO"
                          columnName="DDO Code"
                          allValues={getFilteredElekhaDataForColumn('DDO Code').map(d => d['DDO Code'])}
                          selectedFilters={elekhaColumnFilters['DDO Code']}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="HO"
                          columnName="HO"
                          allValues={getFilteredElekhaDataForColumn('HO').map(d => d.HO)}
                          selectedFilters={elekhaColumnFilters.HO}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="Division"
                          columnName="Division"
                          allValues={getFilteredElekhaDataForColumn('Division').map(d => d.Division)}
                          selectedFilters={elekhaColumnFilters.Division}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="HOA"
                          columnName="HOA"
                          allValues={getFilteredElekhaDataForColumn('HOA').map(d => d.HOA)}
                          selectedFilters={elekhaColumnFilters.HOA}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th>
                        <ColumnHeaderFilter
                          title="Description"
                          columnName="Description"
                          allValues={getFilteredElekhaDataForColumn('Description').map(d => d.Description)}
                          selectedFilters={elekhaColumnFilters.Description}
                          onChange={(col, val) => setElekhaColumnFilters(prev => ({ ...prev, [col]: val }))}
                        />
                      </th>
                      <th className="text-right">Txns</th>
                      <th className="text-right">Receipts (Rs.)</th>
                      <th className="text-right">Payments (Rs.)</th>
                      <th className="text-right">Net Diff (Rs.)</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredElekhaData.length === 0 ? (
                      <tr>
                        <td colSpan={11} className="text-center" style={{ padding: '3rem', color: 'var(--text-secondary)' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '8px' }}>
                            <AlertCircle size={24} style={{ color: 'var(--color-warning)' }} />
                            <span style={{ fontWeight: 600 }}>{isElekhaLoading ? 'Loading consolidated e-Lekha summary...' : 'No consolidated records matching active filters.'}</span>
                          </div>
                        </td>
                      </tr>
                    ) : (
                      paginatedElekhaData.map((row) => {
                        const groupKey = `${row.Month}_${row.HO}_${row.Division}_${row.HOA}`;
                        const isGroupExpanded = !!expandedElekhaGroups[groupKey];
                        const cacheKey = `group_${row.Month}_${row.HO}_${row.Division}_${row.HOA}`;
                        const txnEntry = elekhaTxnCache[cacheKey];

                        return (
                          <React.Fragment key={groupKey}>
                            <tr>
                              <td style={{ whiteSpace: 'nowrap' }}>
                                <button
                                  type="button"
                                  onClick={() => {
                                    const nextState = !isGroupExpanded;
                                    setExpandedElekhaGroups(prev => ({ ...prev, [groupKey]: nextState }));
                                    if (nextState) {
                                      fetchElekhaGroupTxns(row.Month, row.HO, row.Division, row.HOA);
                                    }
                                  }}
                                  className="expand-btn"
                                  title={`Load ${row.txnCount} underlying transactions`}
                                >
                                  {isGroupExpanded ? '−' : '+'}
                                </button>
                                {row.Month || '–'}
                              </td>
                              <td>{row.Region || '–'}</td>
                              <td>{row['DDO Code'] || '–'}</td>
                              <td><strong>{row.HO || '–'}</strong></td>
                              <td>{row.Division || '–'}</td>
                              <td><code>{row.HOA || '–'}</code></td>
                              <td style={{ maxWidth: '220px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={row.Description}>
                                {row.Description || '–'}
                              </td>
                              <td className="text-right" style={{ fontWeight: 600 }}>{row.txnCount}</td>
                              <td className="text-right" style={{ color: row.totalReceipt > 0 ? 'var(--color-success)' : 'inherit', fontWeight: 500 }}>
                                {formatTableValue(row.totalReceipt)}
                              </td>
                              <td className="text-right" style={{ color: row.totalPayment > 0 ? 'var(--color-warning)' : 'inherit', fontWeight: 500 }}>
                                {formatTableValue(row.totalPayment)}
                              </td>
                              <td className="text-right" style={{ color: row.netDiff < 0 ? 'var(--color-error)' : 'var(--color-success)', fontWeight: 600 }}>
                                {formatTableValue(row.netDiff)}
                              </td>
                            </tr>
                            {isGroupExpanded && (
                              <tr className="expanded-row">
                                <td colSpan={11}>
                                  <div className="expanded-content">
                                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '0.5rem', flexWrap: 'wrap', gap: '8px' }}>
                                      <h4 style={{ margin: 0 }}>
                                        Transactions for {row.Month} • {row.HO} • {row.HOA} ({row.txnCount} total{txnEntry?.loaded && txnEntry.rows.length < row.txnCount ? `, showing first ${txnEntry.rows.length}` : ''})
                                      </h4>
                                      <button
                                        type="button"
                                        className="pg-btn"
                                        onClick={() => {
                                          setElekhaDetailMonth(row.Month || 'All');
                                          setElekhaDetailHo(row.HO || 'All');
                                          setElekhaDetailDivision(row.Division || 'All');
                                          setFilterHoa(row.HOA || '');
                                          setFilterRegion('All');
                                          setFilterDdoCode('');
                                          setElekhaSearch('');
                                          setElekhaPage(0);
                                          setElekhaViewMode('detailed');
                                        }}
                                        style={{ padding: '4px 10px', fontSize: '0.78rem' }}
                                      >
                                        Open in Detailed View
                                      </button>
                                    </div>
                                    {txnEntry?.loading ? (
                                      <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--text-secondary)' }}>Loading transactions from server...</div>
                                    ) : txnEntry?.error ? (
                                      <div style={{ padding: '0.75rem', fontSize: '0.85rem', color: 'var(--color-error)' }}>{txnEntry.error}</div>
                                    ) : (
                                      <table className="expanded-table">
                                        <thead>
                                          <tr>
                                            <th>TE Number</th>
                                            <th>Txn Date</th>
                                            <th>DDO Code</th>
                                            <th>Description</th>
                                            <th className="text-right">Receipt (Rs.)</th>
                                            <th className="text-right">Payment (Rs.)</th>
                                            <th>Remark</th>
                                          </tr>
                                        </thead>
                                        <tbody>
                                          {(txnEntry?.rows || []).map((txn, tIdx) => (
                                            <tr key={tIdx}>
                                              <td>{txn['TE Number'] || '–'}</td>
                                              <td>{txn['Txn Date'] || '–'}</td>
                                              <td>{txn['DDO Code'] || '–'}</td>
                                              <td>{txn['Description'] || '–'}</td>
                                              <td className="text-right" style={{ color: parseNumber(txn['Receipt (Rs.)']) > 0 ? 'var(--color-success)' : 'inherit', fontWeight: 600 }}>
                                                {txn['Receipt (Rs.)'] || '–'}
                                              </td>
                                              <td className="text-right" style={{ color: parseNumber(txn['Payment (Rs.)']) > 0 ? 'var(--color-warning)' : 'inherit', fontWeight: 600 }}>
                                                {txn['Payment (Rs.)'] || '–'}
                                              </td>
                                              <td>{txn['Remark'] || '–'}</td>
                                            </tr>
                                          ))}
                                        </tbody>
                                      </table>
                                    )}
                                  </div>
                                </td>
                              </tr>
                            )}
                          </React.Fragment>
                        );
                      })
                    )}
                  </tbody>
                </table>
              ) : (
                <table className="premium-table">
                  <thead>
                    <tr>
                      <th>TE Number</th>
                      <th>Txn Date</th>
                      <th>Month</th>
                      <th>Region</th>
                      <th>DDO</th>
                      <th>HO</th>
                      <th>Division</th>
                      <th>HOA</th>
                      <th>Description</th>
                      <th className="text-right">Receipts</th>
                      <th className="text-right">Payments</th>
                      <th>Remark</th>
                    </tr>
                  </thead>
                  <tbody>
                    {elekhaDetailedRows.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="text-center" style={{ padding: '3rem', color: 'var(--text-secondary)' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '8px' }}>
                            <AlertCircle size={24} style={{ color: 'var(--color-warning)' }} />
                            <span style={{ fontWeight: 600 }}>{elekhaDetailedLoading ? 'Fetching transactions from server...' : 'No transactions found matching active filters.'}</span>
                          </div>
                        </td>
                      </tr>
                    ) : (
                      elekhaDetailedRows.map((row, idx) => (
                        <tr key={idx}>
                          <td>{row['TE Number'] || '–'}</td>
                          <td>{row['Txn Date'] || '–'}</td>
                          <td>{row['Month'] || '–'}</td>
                          <td>{row['Region'] || '–'}</td>
                          <td>{row['DDO Code'] || '–'}</td>
                          <td>{row['HO'] || '–'}</td>
                          <td>{row['Division'] || '–'}</td>
                          <td>{row['HOA'] || '–'}</td>
                          <td style={{ maxWidth: '200px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={row.Description}>
                            {row.Description || '–'}
                          </td>
                          <td className="text-right" style={{ color: parseNumber(row['Receipt (Rs.)']) > 0 ? 'var(--color-success)' : 'inherit' }}>
                            {row['Receipt (Rs.)'] || '–'}
                          </td>
                          <td className="text-right" style={{ color: parseNumber(row['Payment (Rs.)']) > 0 ? 'var(--color-warning)' : 'inherit' }}>
                            {row['Payment (Rs.)'] || '–'}
                          </td>
                          <td style={{ maxWidth: '150px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={row.Remark}>
                            {row.Remark || '–'}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}
            </div>

            {/* Pagination and Exports */}
            {(elekhaViewMode === 'consolidated' ? filteredElekhaData.length : elekhaDetailedTotal) > 0 && (() => {
              const totalElekhaCount = elekhaViewMode === 'consolidated' ? filteredElekhaData.length : elekhaDetailedTotal;
              return (
              <div className="pagination-controls" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div></div>

                <div style={{ display: 'flex', gap: '1rem', alignItems: 'center' }}>
                  <div className="pagination-info">
                    Showing <strong>{elekhaPage * elekhaRowsPerPage + 1}</strong> to <strong>{Math.min((elekhaPage + 1) * elekhaRowsPerPage, totalElekhaCount)}</strong> of <strong>{totalElekhaCount.toLocaleString()}</strong> {elekhaViewMode === 'consolidated' ? 'groups' : 'records'}
                  </div>
                  <select
                    className="custom-select"
                    value={elekhaRowsPerPage}
                    onChange={(e) => {
                      setElekhaRowsPerPage(parseInt(e.target.value, 10));
                      setElekhaPage(0);
                    }}
                    style={{ padding: '0.4rem 2rem 0.4rem 1rem', minWidth: '80px' }}
                  >
                    <option value="25">25 rows</option>
                    <option value="50">50 rows</option>
                    <option value="100">100 rows</option>
                  </select>

                  <div className="pagination-buttons" style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                    <button
                      className="pg-btn"
                      disabled={elekhaPage === 0}
                      onClick={() => setElekhaPage(prev => Math.max(prev - 1, 0))}
                    >
                      <ChevronLeft size={16} /> Prev
                    </button>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <span style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>Page:</span>
                      <input
                        type="text"
                        className="custom-input"
                        value={elekhaPageInput}
                        onChange={(e) => {
                          const val = e.target.value.replace(/\D/g, ''); // only digits
                          setElekhaPageInput(val);
                          if (val) {
                            const pNum = parseInt(val, 10) - 1;
                            const maxPage = Math.ceil(totalElekhaCount / elekhaRowsPerPage) - 1;
                            if (pNum >= 0 && pNum <= maxPage) {
                              setElekhaPage(pNum);
                            }
                          }
                        }}
                        style={{
                          width: '45px',
                          padding: '4px 6px',
                          borderRadius: '4px',
                          border: '1px solid var(--border-color)',
                          backgroundColor: 'var(--bg-input)',
                          color: 'var(--text-primary)',
                          height: '30px',
                          textAlign: 'center',
                          fontSize: '0.85rem'
                        }}
                      />
                      <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>/ {Math.ceil(totalElekhaCount / elekhaRowsPerPage)}</span>
                    </div>

                    <button
                      className="pg-btn"
                      disabled={(elekhaPage + 1) * elekhaRowsPerPage >= totalElekhaCount}
                      onClick={() => setElekhaPage(prev => prev + 1)}
                    >
                      Next <ChevronRight size={16} />
                    </button>
                  </div>
                </div>
              </div>
              );
            })()}
          </>
        )}

        {/* Tab 3: Rebuilt Vertical Revenue Report View (Horizontal Matrix Comparison Grid) */}
        {activeTab === 'revenue' && (
          IS_VERTICAL_REVENUE_UNDER_MAINTENANCE ? (
            <div style={{
              display: 'flex',
              flexDirection: 'column',
              alignItems: 'center',
              justifyContent: 'center',
              padding: '5rem 2rem',
              textAlign: 'center',
              backgroundColor: 'rgba(201, 162, 39, 0.03)',
              border: '1px dashed var(--border-color)',
              borderRadius: 'var(--radius-lg)',
              margin: '1.5rem 0'
            }}>
              <div style={{
                width: '76px',
                height: '76px',
                borderRadius: '50%',
                backgroundColor: 'rgba(217, 154, 61, 0.15)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                color: 'var(--color-warning)',
                marginBottom: '1.25rem',
                border: '1px solid rgba(217, 154, 61, 0.3)',
                boxShadow: '0 0 24px rgba(217, 154, 61, 0.12)'
              }}>
                <Wrench size={38} />
              </div>

              <h2 style={{
                fontFamily: 'var(--font-display)',
                fontSize: '1.75rem',
                color: 'var(--text-primary)',
                marginBottom: '0.65rem'
              }}>
                Vertical Revenue Report
              </h2>

              <div style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: '8px',
                padding: '6px 18px',
                backgroundColor: 'rgba(217, 154, 61, 0.15)',
                color: 'var(--color-warning)',
                borderRadius: '50px',
                fontWeight: 700,
                fontSize: '1.05rem',
                letterSpacing: '0.3px',
                marginBottom: '1rem',
                border: '1px solid rgba(217, 154, 61, 0.3)'
              }}>
                <AlertTriangle size={20} />
                This is under maintenance
              </div>

              <p style={{
                color: 'var(--text-secondary)',
                fontSize: '0.95rem',
                maxWidth: '540px',
                lineHeight: '1.6'
              }}>
                The Vertical Revenue module is currently undergoing scheduled maintenance. Please check back later.
              </p>
            </div>
          ) : (
            <>
              {isRevenueLoading && (
                <div style={{ padding: '0.85rem 1rem', marginBottom: '0.75rem', borderRadius: 'var(--radius-md)', backgroundColor: 'rgba(201, 162, 39, 0.08)', border: '1px solid rgba(201, 162, 39, 0.25)', color: 'var(--text-primary)', fontSize: '0.88rem', display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <RefreshCw size={15} className="spin" /> Loading Vertical Revenue summary...
                </div>
              )}
              {/* Filter Headers section */}
              <div className="card-title-row" style={{ display: 'flex', flexDirection: 'column', alignItems: 'stretch', gap: '1.25rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '1.5rem' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div>
                    <h2 style={{ fontSize: '1.4rem' }}>Vertical Revenue Report Matrix</h2>
                    <p style={{ color: 'var(--text-secondary)', fontSize: '0.85rem', marginTop: '0.2rem' }}>
                      Horizontal comparative revenue flow report grouped by Category and HOA across HO, Division, or Region columns
                    </p>
                  </div>
                </div>

                {/* Selector filters row */}
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '1rem', alignItems: 'center' }}>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                    <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Type</label>
                    <select
                      className="custom-select"
                      value={revenueType}
                      onChange={(e) => setRevenueType(e.target.value)}
                      style={{ minWidth: '100px' }}
                    >
                      <option value="Month">Month</option>
                      <option value="Day">Day</option>
                    </select>
                  </div>

                  {revenueType === 'Month' ? (
                    <>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Period 1 From</label>
                        <select className="custom-select" value={p1From} onChange={(e) => setP1From(e.target.value)}>
                          {uniqueMonths.map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>To</label>
                        <select className="custom-select" value={p1To} onChange={(e) => setP1To(e.target.value)}>
                          {uniqueMonths.map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                      </div>

                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Period 2 From</label>
                        <select className="custom-select" value={p2From} onChange={(e) => setP2From(e.target.value)}>
                          {uniqueMonths.map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>To</label>
                        <select className="custom-select" value={p2To} onChange={(e) => setP2To(e.target.value)}>
                          {uniqueMonths.map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                      </div>
                    </>
                  ) : (
                    <>
                      {/* Day date range selectors */}
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Period 1 From</label>
                        <input type="date" className="mini-input" value={p1FromDate} onChange={(e) => setP1FromDate(e.target.value)} style={{ padding: '0.55rem', height: '37px' }} />
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>To</label>
                        <input type="date" className="mini-input" value={p1ToDate} onChange={(e) => setP1ToDate(e.target.value)} style={{ padding: '0.55rem', height: '37px' }} />
                      </div>

                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Period 2 From</label>
                        <input type="date" className="mini-input" value={p2FromDate} onChange={(e) => setP2FromDate(e.target.value)} style={{ padding: '0.55rem', height: '37px' }} />
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>To</label>
                        <input type="date" className="mini-input" value={p2ToDate} onChange={(e) => setP2ToDate(e.target.value)} style={{ padding: '0.55rem', height: '37px' }} />
                      </div>
                    </>
                  )}

                  <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                    <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Report Type</label>
                    <select
                      className="custom-select"
                      value={reportType}
                      onChange={(e) => setReportType(e.target.value)}
                      style={{ minWidth: '100px' }}
                    >
                      <option value="Detail">Detail</option>
                      <option value="Summary">Summary</option>
                    </select>
                  </div>

                  <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                    <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Group by</label>
                    <div style={{ display: 'flex', border: '1px solid var(--border-color)', borderRadius: 'var(--radius-sm)', overflow: 'hidden', height: '37px' }}>
                      <button
                        onClick={() => setGroupBy('ho')}
                        style={{
                          border: 'none',
                          padding: '0 0.75rem',
                          fontSize: '0.8rem',
                          fontWeight: 600,
                          cursor: 'pointer',
                          backgroundColor: groupBy === 'ho' ? 'var(--color-primary)' : 'var(--bg-input)',
                          color: groupBy === 'ho' ? '#14210f' : 'var(--text-secondary)'
                        }}
                      >
                        HO-wise
                      </button>
                      <button
                        onClick={() => setGroupBy('division')}
                        style={{
                          border: 'none',
                          padding: '0 0.75rem',
                          fontSize: '0.8rem',
                          fontWeight: 600,
                          cursor: 'pointer',
                          backgroundColor: groupBy === 'division' ? 'var(--color-primary)' : 'var(--bg-input)',
                          color: groupBy === 'division' ? '#14210f' : 'var(--text-secondary)'
                        }}
                      >
                        Division-wise
                      </button>
                      <button
                        onClick={() => setGroupBy('region')}
                        style={{
                          border: 'none',
                          padding: '0 0.75rem',
                          fontSize: '0.8rem',
                          fontWeight: 600,
                          cursor: 'pointer',
                          backgroundColor: groupBy === 'region' ? 'var(--color-primary)' : 'var(--bg-input)',
                          color: groupBy === 'region' ? '#14210f' : 'var(--text-secondary)'
                        }}
                      >
                        Region-wise
                      </button>
                    </div>
                  </div>

                  <button
                    className="pg-btn"
                    onClick={handleGenerate}
                    style={{
                      alignSelf: 'flex-end',
                      height: '37px',
                      padding: '0 1.5rem',
                      backgroundColor: 'var(--color-primary)',
                      color: '#14210f',
                      fontWeight: 'bold',
                      border: 'none'
                    }}
                  >
                    Generate
                  </button>
                </div>
              </div>

              {/* Generated Comparative Table section */}
              {!verticalRevenueReportData ? (
                <div className="empty-state" style={{ padding: '3rem 0' }}>
                  <AlertCircle />
                  <p>Click the <strong>Generate</strong> button to render the vertical revenue matrix comparison.</p>
                </div>
              ) : (
                <>
                  {/* Vertical Revenue KPIs Summary Bar */}
                  {revenueKpis && (
                    <div
                      className="budget-summary-bar revenue-kpi-grid"
                      style={{
                        display: 'grid',
                        gridTemplateColumns: 'repeat(4, minmax(0, 1fr))',
                        gap: '0.85rem',
                        marginBottom: '1.5rem'
                      }}
                    >
                      {['CCS', 'FS', 'IRGB', 'MO', 'Parcel', 'PLI', 'RPLI', 'Gross'].map(cat => {
                        const data = revenueKpis[cat] || { p1: 0, p2: 0 };
                        const label = translateCategoryVal(cat);
                        const isGross = cat === 'Gross';

                        return (
                          <div
                            key={cat}
                            className="budget-summary-card"
                            style={{
                              padding: '1.1rem 1.35rem',
                              border: isGross ? '2px solid var(--color-primary)' : '1px solid var(--border-color)',
                              backgroundColor: isGross ? 'rgba(14, 165, 233, 0.08)' : 'var(--bg-card)',
                              boxShadow: 'var(--shadow-sm)',
                              borderRadius: 'var(--radius-md)'
                            }}
                          >
                            <h5 style={{ fontSize: '1.05rem', margin: '0 0 10px 0', textTransform: 'uppercase', fontWeight: 800, color: isGross ? 'var(--color-primary)' : 'rgba(255, 255, 255, 0.95)', letterSpacing: '0.5px' }}>
                              {label}
                            </h5>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                              <div style={{ fontSize: '1.2rem', fontWeight: 800, color: 'var(--text-primary)', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                                <span style={{ fontSize: '0.88rem', color: 'var(--text-secondary)', fontWeight: 600 }}>{getPeriodLabel(1)}:</span>
                                <span>{formatINR(data.p1)}</span>
                              </div>
                              <div style={{ fontSize: '1.2rem', fontWeight: 800, color: isGross ? 'var(--color-primary)' : '#4ade80', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                                <span style={{ fontSize: '0.88rem', color: 'var(--text-secondary)', fontWeight: 600 }}>{getPeriodLabel(2)}:</span>
                                <span>{formatINR(data.p2)}</span>
                              </div>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}

                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', margin: '1.25rem 0', flexWrap: 'wrap', gap: '1rem' }}>
                    <div style={{ fontSize: '0.85rem', color: 'var(--text-secondary)' }}>
                      Displaying Period comparison: <strong>Period 1</strong> vs <strong>Period 2</strong> (Grouped by {generatedConfig.groupBy === 'ho' ? 'HO' : generatedConfig.groupBy === 'division' ? 'Division' : 'Region'})
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                      <button
                        type="button"
                        className={`pg-btn ${isRevenueChartMode ? 'active' : ''}`}
                        onClick={() => setIsRevenueChartMode(!isRevenueChartMode)}
                        style={{
                          height: '36px',
                          padding: '0 14px',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          fontWeight: 'bold',
                          backgroundColor: isRevenueChartMode ? 'var(--color-primary)' : 'var(--bg-input)',
                          color: isRevenueChartMode ? '#14210f' : 'var(--text-secondary)',
                          border: '1px solid var(--border-color)',
                          borderRadius: 'var(--radius-sm)'
                        }}
                      >
                        <BarChart2 size={14} /> Chart Options
                      </button>

                      <div className="export-dropdown" onClick={(e) => e.stopPropagation()}>
                        <button
                          type="button"
                          className="export-trigger"
                          onClick={() => setRevenueExportMenuOpen(o => !o)}
                          disabled={!verticalRevenueReportData}
                          style={{ height: '36px', padding: '0 14px', fontSize: '0.85rem' }}
                        >
                          <Download size={14} /> Export
                          <ChevronDown size={14} className={`chev ${revenueExportMenuOpen ? 'open' : ''}`} />
                        </button>
                        {revenueExportMenuOpen && (
                          <div className="export-menu" role="menu">
                            <button type="button" role="menuitem" className="export-item pdf" onClick={() => { handleExportRevenuePDF(); setRevenueExportMenuOpen(false); }}>
                              <FileDown size={16} /> Export to PDF
                            </button>
                            <button type="button" role="menuitem" className="export-item excel" onClick={() => { handleExportExcel(); setRevenueExportMenuOpen(false); }}>
                              <FileSpreadsheet size={16} /> Export to Excel
                            </button>
                            <button type="button" role="menuitem" className="export-item csv" onClick={() => { handleExportCSV(); setRevenueExportMenuOpen(false); }}>
                              <FileText size={16} /> Export to CSV
                            </button>
                          </div>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Revenue Chart Collapsible Panel */}
                  {isRevenueChartMode && revenueChartData.length > 0 && (
                    <div
                      className="chart-panel"
                      style={{
                        backgroundColor: 'rgba(0, 0, 0, 0.2)',
                        border: '1px solid var(--border-color)',
                        borderRadius: 'var(--radius-md)',
                        padding: '1.5rem',
                        marginBottom: '1.5rem'
                      }}
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.25rem', flexWrap: 'wrap', gap: '1rem' }}>
                        <div>
                          <h4 style={{ margin: 0, color: 'var(--text-primary)' }}>Vertical Revenue Category Comparison</h4>
                          <p style={{ margin: '4px 0 0 0', fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                            Comparing total receipts of Period 1 (P1) vs Period 2 (P2) across categories.
                          </p>
                        </div>

                        <div style={{ display: 'flex', gap: '8px' }}>
                          {['bar', 'line', 'pie'].map(t => (
                            <button
                              key={t}
                              onClick={() => setSelectedRevenueChartType(t)}
                              className={`pg-btn ${selectedRevenueChartType === t ? 'active' : ''}`}
                              style={{
                                height: '30px',
                                padding: '0 12px',
                                fontSize: '0.8rem',
                                backgroundColor: selectedRevenueChartType === t ? 'var(--color-primary)' : 'var(--bg-input)'
                              }}
                            >
                              {t.toUpperCase()} CHART
                            </button>
                          ))}
                        </div>
                      </div>

                      {selectedRevenueChartType === 'pie' ? (
                        <SVGPieChart
                          data={revenueChartData}
                          colors={['#c9a227', '#1f6f5c', '#a97e1f', '#4c7ea8', '#8a6d2f', '#2f9e6b', '#b08d3e']}
                        />
                      ) : selectedRevenueChartType === 'bar' ? (
                        <SVGBarChart
                          data={revenueChartData}
                          colors={['#c9a227', '#1f6f5c']}
                        />
                      ) : (
                        <SVGLineChart
                          data={revenueChartData}
                          colors={['#c9a227', '#1f6f5c']}
                        />
                      )}

                      {selectedRevenueChartType !== 'pie' && (
                        <div style={{ display: 'flex', justifyContent: 'center', gap: '20px', marginTop: '15px', fontSize: '0.85rem' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            <span style={{ display: 'inline-block', width: '12px', height: '12px', backgroundColor: '#c9a227', borderRadius: '2px' }}></span>
                            <span>{getPeriodLabel(1)}</span>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                            <span style={{ display: 'inline-block', width: '12px', height: '12px', backgroundColor: '#1f6f5c', borderRadius: '2px' }}></span>
                            <span>{getPeriodLabel(2)}</span>
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  <TopScrollbar targetRef={revenueTableWrapperRef} />
                  <div ref={revenueTableWrapperRef} className="table-wrapper top-scrollbar" style={{ maxHeight: '144vh', overflowY: 'auto', overflowX: 'auto', position: 'relative' }}>
                    <table className="premium-table">
                      <thead>
                        <tr>
                          <th rowSpan={2} style={{ verticalAlign: 'middle', borderBottomWidth: '2px' }}>
                            <ColumnHeaderFilter
                              title="Category"
                              columnName="Category"
                              allValues={hoaList.map(d => d.Category)}
                              selectedFilters={revenueColumnFilters['Category']}
                              onChange={(col, val) => setRevenueColumnFilters(prev => ({ ...prev, [col]: val }))}
                            />
                          </th>
                          <th rowSpan={2} style={{ verticalAlign: 'middle', borderBottomWidth: '2px' }}>
                            <ColumnHeaderFilter
                              title="HOA"
                              columnName="HOA"
                              allValues={hoaList.map(d => String(d['HOA Code'] || '').trim())}
                              selectedFilters={revenueColumnFilters['HOA']}
                              onChange={(col, val) => setRevenueColumnFilters(prev => ({ ...prev, [col]: val }))}
                            />
                          </th>
                          <th rowSpan={2} style={{ verticalAlign: 'middle', borderBottomWidth: '2px' }}>
                            <ColumnHeaderFilter
                              title="Description"
                              columnName="Description"
                              allValues={hoaList.map(d => String(d.Description || '').trim())}
                              selectedFilters={revenueColumnFilters['Description']}
                              onChange={(col, val) => setRevenueColumnFilters(prev => ({ ...prev, [col]: val }))}
                            />
                          </th>

                          {/* Level 1: Office Column groups */}
                          {verticalRevenueReportData.uniqueUnits.map((u, uIdx) => (
                            <th key={uIdx} colSpan={2} className="text-center" style={{ borderBottom: '1px solid var(--border-color)', borderLeft: '1px solid var(--border-color)' }}>
                              <ColumnHeaderFilter
                                title={u.label}
                                columnName="Unit"
                                allValues={verticalRevenueReportData.allRawUnits}
                                selectedFilters={revenueColumnFilters['Unit']}
                                onChange={(col, val) => setRevenueColumnFilters(prev => ({ ...prev, [col]: val }))}
                              />
                            </th>
                          ))}

                          {/* Gross Total Column Header */}
                          <th colSpan={2} className="text-center" style={{ borderBottom: '1px solid var(--border-color)', borderLeft: '2px solid var(--border-color)', fontWeight: 'bold' }}>
                            Gross Total
                          </th>
                        </tr>
                        <tr>
                          {/* Level 2: Period sub-columns */}
                          {verticalRevenueReportData.uniqueUnits.map((u, uIdx) => (
                            <React.Fragment key={uIdx}>
                              <th className="text-center" style={{ fontSize: '0.75rem', padding: '0.5rem', borderLeft: '1px solid var(--border-color)', borderBottomWidth: '2px' }}>
                                {getPeriodLabel(1)}
                              </th>
                              <th className="text-center" style={{ fontSize: '0.75rem', padding: '0.5rem', borderBottomWidth: '2px' }}>
                                {getPeriodLabel(2)}
                              </th>
                            </React.Fragment>
                          ))}
                          {/* Gross Total Period sub-headers */}
                          <th className="text-center" style={{ fontSize: '0.75rem', padding: '0.5rem', borderLeft: '2px solid var(--border-color)', borderBottomWidth: '2px', fontWeight: 'bold' }}>
                            {getPeriodLabel(1)}
                          </th>
                          <th className="text-center" style={{ fontSize: '0.75rem', padding: '0.5rem', borderBottomWidth: '2px', fontWeight: 'bold' }}>
                            {getPeriodLabel(2)}
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {verticalRevenueReportData.categoriesOrder.map(cat => {
                          const hoas = verticalRevenueReportData.groupedHoas[cat] || [];
                          const clsRow = `rev-row-${cat.toLowerCase().replace(/\s+/g, '-')}`;
                          const clsTotal = `rev-row-${cat.toLowerCase().replace(/\s+/g, '-')}-total`;

                          return (
                            <React.Fragment key={cat}>
                              {/* Render detail HOA rows under this category (if detail is selected) */}
                              {generatedConfig.reportType === 'Detail' && hoas.map(hoa => {
                                const hoaCode = String(hoa['HOA Code'] || '').trim();
                                return (
                                  <tr key={hoaCode} className={clsRow}>
                                    <td style={{ fontWeight: 500 }}>{translateCategoryVal(cat)}</td>
                                    <td><code>{hoaCode}</code></td>
                                    <td style={{ maxWidth: '180px', overflow: 'hidden', textOverflow: 'ellipsis' }} title={hoa.Description}>
                                      {hoa.Description}
                                    </td>
                                    {verticalRevenueReportData.uniqueUnits.map((g, gIdx) => {
                                      const val1 = verticalRevenueReportData.p1Totals[`${hoaCode}_${g.name}`] || 0;
                                      const val2 = verticalRevenueReportData.p2Totals[`${hoaCode}_${g.name}`] || 0;
                                      return (
                                        <React.Fragment key={gIdx}>
                                          <td className="text-right" style={{ borderLeft: '1px solid rgba(255,255,255,0.05)' }}>{formatTableValue(val1)}</td>
                                          <td className="text-right">{formatTableValue(val2)}</td>
                                        </React.Fragment>
                                      );
                                    })}
                                    {/* Gross Total cells per row */}
                                    <td className="text-right" style={{ borderLeft: '2px solid var(--border-color)', fontWeight: 600 }}>
                                      {formatTableValue(verticalRevenueReportData.rowP1Gross[hoaCode] || 0)}
                                    </td>
                                    <td className="text-right" style={{ fontWeight: 600 }}>
                                      {formatTableValue(verticalRevenueReportData.rowP2Gross[hoaCode] || 0)}
                                    </td>
                                  </tr>
                                );
                              })}

                              {/* Subtotal row for Category */}
                              <tr className={clsTotal}>
                                <td style={{ textTransform: 'uppercase', fontWeight: 'bold' }}>{translateCategoryVal(cat)} Total</td>
                                <td></td>
                                <td></td>
                                {verticalRevenueReportData.uniqueUnits.map((g, gIdx) => {
                                  const catVal1 = verticalRevenueReportData.p1CatTotals[`${cat}_${g.name}`] || 0;
                                  const catVal2 = verticalRevenueReportData.p2CatTotals[`${cat}_${g.name}`] || 0;
                                  return (
                                    <React.Fragment key={gIdx}>
                                      <td className="text-right" style={{ borderLeft: '1px solid rgba(255,255,255,0.08)' }}>{formatTableValue(catVal1)}</td>
                                      <td className="text-right">{formatTableValue(catVal2)}</td>
                                    </React.Fragment>
                                  );
                                })}
                                {/* Category Gross Total cells */}
                                <td className="text-right" style={{ borderLeft: '2px solid var(--border-color)', fontWeight: 'bold' }}>
                                  {formatTableValue(verticalRevenueReportData.catP1Gross[cat] || 0)}
                                </td>
                                <td className="text-right" style={{ fontWeight: 'bold' }}>
                                  {formatTableValue(verticalRevenueReportData.catP2Gross[cat] || 0)}
                                </td>
                              </tr>
                            </React.Fragment>
                          );
                        })}

                        {/* Bottom Gross Total Row */}
                        <tr className="rev-row-grand-total">
                          <td style={{ fontWeight: 800 }}>GROSS TOTAL</td>
                          <td></td>
                          <td></td>
                          {verticalRevenueReportData.uniqueUnits.map((g, gIdx) => {
                            const uVal1 = verticalRevenueReportData.unitP1Gross[g.name] || 0;
                            const uVal2 = verticalRevenueReportData.unitP2Gross[g.name] || 0;
                            return (
                              <React.Fragment key={gIdx}>
                                <td className="text-right" style={{ borderLeft: '1px solid var(--border-color)' }}>{formatTableValue(uVal1)}</td>
                                <td className="text-right">{formatTableValue(uVal2)}</td>
                              </React.Fragment>
                            );
                          })}
                          {/* Grand Total cells */}
                          <td className="text-right" style={{ borderLeft: '2px solid var(--border-color)' }}>
                            {formatTableValue(verticalRevenueReportData.grandP1Gross)}
                          </td>
                          <td className="text-right">
                            {formatTableValue(verticalRevenueReportData.grandP2Gross)}
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  </div>

                  {/* Bottom Bar Controls (Export options left, Stats right) */}
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '1rem', marginTop: '1.5rem', paddingTop: '1rem', borderTop: '1px solid var(--border-color)' }}>
<div></div>

                    {/* Bottom Right Stats */}
                    <div style={{ fontSize: '0.75rem', color: 'var(--text-secondary)', letterSpacing: '0.5px', fontFamily: 'monospace', textTransform: 'uppercase' }}>
                      ROWS: <strong>{datasetStats.rows.toLocaleString()}</strong> | HOAs: <strong>{datasetStats.hoas}</strong> | HOs: <strong>{datasetStats.hos}</strong> | Divisions: <strong>{datasetStats.divisions}</strong> | Regions: <strong>{datasetStats.regions}</strong>
                    </div>
                  </div>
                </>
              )}
            </>
          )
        )}

        {/* Tab 4: User Management View (SA only) */}
        {activeTab === 'users' && currentUser && currentUser.type === 'SA' && (
          <>
            <div className="card-title-row" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid var(--border-color)', paddingBottom: '1.25rem' }}>
              <div>
                <h2>User Management</h2>
                <p style={{ color: 'var(--text-secondary)', fontSize: '0.85rem', marginTop: '0.2rem' }}>
                  Create, edit, reset passwords, and delete user credentials.
                </p>
              </div>
              <button
                onClick={() => {
                  resetUserManagementForm();
                  setShowUserModal(true);
                }}
                className="pg-btn"
                style={{
                  backgroundColor: 'var(--color-primary)',
                  color: '#14210f',
                  border: 'none',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '6px',
                  fontWeight: 'bold',
                  height: '38px',
                  padding: '0 1.25rem'
                }}
              >
                <Plus size={16} /> Add User
              </button>
            </div>

            <div className="table-wrapper" style={{ marginTop: '1.5rem' }}>
              <table className="premium-table">
                <thead>
                  <tr>
                    <th>User ID</th>
                    <th>Name</th>
                    <th>Mobile No.</th>
                    <th>Office</th>
                    <th>Type</th>
                    <th>Status / Password</th>
                    <th style={{ textAlign: 'center' }}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {usersList.map((u) => {
                    const isMaster = u.user_id === '10032853';
                    const isSA = u.type === 'SA';
                    const canDelete = !isMaster && (!isSA || currentUser.user_id === '10032853');

                    return (
                      <tr key={u.user_id}>
                        <td>
                          <code style={{ fontSize: '0.9rem', fontWeight: 'bold' }}>{u.user_id}</code>
                          {isMaster && (
                            <span style={{
                              marginLeft: '8px',
                              fontSize: '0.7rem',
                              backgroundColor: 'rgba(99, 102, 241, 0.2)',
                              color: '#818cf8',
                              padding: '2px 6px',
                              borderRadius: '4px',
                              fontWeight: 'bold'
                            }}>
                              MASTER
                            </span>
                          )}
                        </td>
                        <td style={{ fontWeight: 500 }}>{u.name}</td>
                        <td>{u.mobile_no}</td>
                        <td>{u.office}</td>
                        <td>
                          <span style={{
                            fontSize: '0.75rem',
                            fontWeight: 'bold',
                            padding: '3px 8px',
                            borderRadius: '4px',
                            backgroundColor: u.type === 'SA' ? 'rgba(239, 68, 68, 0.15)' : 'rgba(16, 185, 129, 0.15)',
                            color: u.type === 'SA' ? '#f87171' : '#34d399'
                          }}>
                            {u.type}
                          </span>
                        </td>
                        <td>
                          {u.needs_password_change ? (
                            <span style={{ color: 'var(--color-warning)', fontSize: '0.8rem', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                              <Key size={12} /> Default (Requires Change)
                            </span>
                          ) : (
                            <span style={{ color: 'var(--color-success)', fontSize: '0.8rem', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                              <CheckCircle size={12} /> Set
                            </span>
                          )}
                        </td>
                        <td>
                          <div style={{ display: 'flex', gap: '8px', justifyContent: 'center' }}>
                            <button
                              onClick={() => handleEditClick(u)}
                              className="pg-btn"
                              style={{
                                padding: '4px 8px',
                                fontSize: '0.8rem',
                                border: '1px solid var(--border-color)',
                                backgroundColor: 'var(--bg-input)',
                                color: 'var(--text-primary)',
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px'
                              }}
                              disabled={isMaster && currentUser.user_id !== '10032853'}
                            >
                              <Edit size={12} /> Edit
                            </button>
                            <button
                              onClick={() => handleResetUserPassword(u.user_id)}
                              className="pg-btn"
                              style={{
                                padding: '4px 8px',
                                fontSize: '0.8rem',
                                border: '1px solid var(--color-warning)',
                                color: 'var(--color-warning)',
                                backgroundColor: 'transparent',
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px'
                              }}
                              disabled={isMaster}
                            >
                              <RefreshCw size={12} /> Reset Pass
                            </button>
                            <button
                              onClick={() => handleDeleteUser(u.user_id)}
                              className="pg-btn"
                              style={{
                                padding: '4px 8px',
                                fontSize: '0.8rem',
                                border: '1px solid rgba(239, 68, 68, 0.4)',
                                color: 'var(--color-error)',
                                backgroundColor: 'rgba(239, 68, 68, 0.05)',
                                display: 'inline-flex',
                                alignItems: 'center',
                                gap: '4px'
                              }}
                              disabled={!canDelete}
                              title={isMaster ? 'Master user cannot be deleted' : (!canDelete ? 'Only Master user can delete SA users' : '')}
                            >
                              <Trash2 size={12} /> Delete
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Modal Dialog for Add/Edit User */}
            {showUserModal && (
              <div style={{
                position: 'fixed',
                top: 0,
                left: 0,
                right: 0,
                bottom: 0,
                backgroundColor: 'rgba(0, 0, 0, 0.65)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                zIndex: 9999,
                padding: '20px'
              }}>
                <div style={{
                  backgroundColor: 'var(--bg-card)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 'var(--radius-lg)',
                  width: '100%',
                  maxWidth: '480px',
                  padding: '30px',
                  boxShadow: 'var(--shadow-premium)'
                }}>
                  <h3 style={{ fontSize: '1.25rem', marginBottom: '1.25rem' }}>
                    {isEditingUser ? 'Edit User Details' : 'Add New User'}
                  </h3>

                  <form onSubmit={handleCreateOrUpdateUser} style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>User ID (8-digit)</label>
                      <input
                        type="text"
                        placeholder="e.g. 10032853"
                        className="custom-input"
                        value={manageUserId}
                        onChange={(e) => setManageUserId(e.target.value.replace(/\D/g, '').substring(0, 8))}
                        disabled={isEditingUser}
                        style={{ height: '38px', width: '100%', boxSizing: 'border-box' }}
                      />
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Name</label>
                      <input
                        type="text"
                        placeholder="e.g. GORVADIYA"
                        className="custom-input"
                        value={manageName}
                        onChange={(e) => setManageName(e.target.value)}
                        style={{ height: '38px', width: '100%', boxSizing: 'border-box' }}
                      />
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Mobile No. (10-digit)</label>
                      <input
                        type="text"
                        placeholder="e.g. 9033201981"
                        className="custom-input"
                        value={manageMobileNo}
                        onChange={(e) => setManageMobileNo(e.target.value.replace(/\D/g, '').substring(0, 10))}
                        style={{ height: '38px', width: '100%', boxSizing: 'border-box' }}
                      />
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>
                        Office Access ({manageOffices.length} Selected)
                      </label>
                      <div style={{ border: '1px solid var(--border-color)', borderRadius: 'var(--radius-sm)', padding: '10px', backgroundColor: 'var(--bg-input)' }}>
                        <div style={{ display: 'flex', gap: '8px', marginBottom: '8px' }}>
                          <input
                            type="text"
                            placeholder="Search offices..."
                            value={officeSearchQuery}
                            onChange={(e) => setOfficeSearchQuery(e.target.value)}
                            className="custom-input"
                            style={{ height: '32px', fontSize: '0.8rem', flex: 1, padding: '0 8px', boxSizing: 'border-box' }}
                          />
                          <button
                            type="button"
                            onClick={() => setManageOffices(officeMapping.map(o => String(o['Office ID'])))}
                            className="pg-btn"
                            style={{ padding: '0 8px', fontSize: '0.75rem', height: '32px', cursor: 'pointer' }}
                          >
                            Select All
                          </button>
                          <button
                            type="button"
                            onClick={() => setManageOffices([])}
                            className="pg-btn"
                            style={{ padding: '0 8px', fontSize: '0.75rem', height: '32px', cursor: 'pointer' }}
                          >
                            Clear
                          </button>
                        </div>
                        <div style={{ maxHeight: '120px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '6px', paddingRight: '4px' }}>
                          {officeMapping
                            .filter(o => {
                              const search = officeSearchQuery.toLowerCase();
                              return (
                                String(o['Office ID']).includes(search) ||
                                String(o['Office Name']).toLowerCase().includes(search)
                              );
                            })
                            .map(o => {
                              const oId = String(o['Office ID']);
                              const isChecked = manageOffices.includes(oId);
                              return (
                                <label key={oId} style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '0.8rem', cursor: 'pointer', color: 'var(--text-primary)' }}>
                                  <input
                                    type="checkbox"
                                    checked={isChecked}
                                    onChange={(e) => {
                                      if (e.target.checked) {
                                        setManageOffices([...manageOffices, oId]);
                                      } else {
                                        setManageOffices(manageOffices.filter(id => id !== oId));
                                      }
                                    }}
                                  />
                                  <span>{o['Office Name']} ({oId})</span>
                                </label>
                              );
                            })
                          }
                        </div>
                      </div>
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>
                        Tab Rights Access
                      </label>
                      <div style={{ border: '1px solid var(--border-color)', borderRadius: 'var(--radius-sm)', padding: '10px', backgroundColor: 'var(--bg-input)', display: 'flex', flexDirection: 'column', gap: '8px' }}>
                        {[
                          { key: 'budget', label: 'Budget Report' },
                          { key: 'elekha', label: 'e-Lekha Transactions' },
                          { key: 'revenue', label: 'Vertical Revenue' },
                          { key: 'users', label: 'User Management (SA)' },
                          { key: 'sync', label: 'Database Sync (SA)' }
                        ].map(r => {
                          const isChecked = manageRights.includes(r.key);
                          return (
                            <label key={r.key} style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '0.8rem', cursor: 'pointer', color: 'var(--text-primary)' }}>
                              <input
                                type="checkbox"
                                checked={isChecked}
                                onChange={(e) => {
                                  if (e.target.checked) {
                                    setManageRights([...manageRights, r.key]);
                                  } else {
                                    setManageRights(manageRights.filter(key => key !== r.key));
                                  }
                                }}
                              />
                              <span>{r.label}</span>
                            </label>
                          );
                        })}
                      </div>
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>User Type</label>
                      <select
                        className="custom-select"
                        value={manageType}
                        onChange={(e) => setManageType(e.target.value)}
                        disabled={manageUserId === '10032853'}
                        style={{ height: '38px', width: '100%' }}
                      >
                        <option value="View">View (Reader)</option>
                        <option value="SA">SA (Administrator)</option>
                      </select>
                    </div>

                    {!isEditingUser && (
                      <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)', backgroundColor: 'var(--bg-input)', padding: '8px 12px', borderRadius: '4px', border: '1px solid var(--border-color)' }}>
                        ℹ️ New users are assigned the default password <strong>Ahd@12345</strong> and must change it on their first login.
                      </div>
                    )}

                    {userManagementError && (
                      <div style={{
                        color: 'var(--color-error)',
                        fontSize: '0.8rem',
                        backgroundColor: 'rgba(239, 68, 68, 0.1)',
                        padding: '10px',
                        borderRadius: 'var(--radius-sm)',
                        border: '1px solid rgba(239, 68, 68, 0.2)',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '6px'
                      }}>
                        <AlertTriangle size={14} />
                        <span>{userManagementError}</span>
                      </div>
                    )}

                    <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '1rem' }}>
                      <button
                        type="button"
                        onClick={() => {
                          setShowUserModal(false);
                          resetUserManagementForm();
                        }}
                        className="pg-btn"
                        style={{
                          backgroundColor: 'transparent',
                          border: '1px solid var(--border-color)',
                          color: 'var(--text-secondary)'
                        }}
                      >
                        Cancel
                      </button>
                      <button
                        type="submit"
                        className="pg-btn"
                        style={{
                          backgroundColor: 'var(--color-primary)',
                          color: '#14210f',
                          border: 'none',
                          fontWeight: 'bold'
                        }}
                      >
                        Save User
                      </button>
                    </div>
                  </form>
                </div>
              </div>
            )}
            {showChangePasswordModal && (
              <div style={{
                position: 'fixed',
                top: 0,
                left: 0,
                right: 0,
                bottom: 0,
                backgroundColor: 'rgba(0, 0, 0, 0.65)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                zIndex: 9999,
                padding: '20px'
              }}>
                <div style={{
                  backgroundColor: 'var(--bg-card)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 'var(--radius-lg)',
                  width: '100%',
                  maxWidth: '450px',
                  padding: '30px',
                  boxShadow: 'var(--shadow-premium)'
                }}>
                  <div style={{ fontSize: '2.5rem', marginBottom: '15px', textAlign: 'center' }}>🔑</div>
                  <h3 style={{ fontSize: '1.25rem', marginBottom: '1.25rem', textAlign: 'center', color: 'var(--text-primary)', fontWeight: 'bold' }}>
                    Change Password
                  </h3>

                  <form onSubmit={handleVoluntaryPasswordChange} style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Current Password</label>
                      <div style={{ position: 'relative' }}>
                        <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                        <input
                          type="password"
                          placeholder="Enter Current Password"
                          value={vCurrentPassword}
                          onChange={(e) => setVCurrentPassword(e.target.value)}
                          className="custom-input"
                          style={{ paddingLeft: '38px', width: '100%', height: '38px', boxSizing: 'border-box' }}
                        />
                      </div>
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>New Password</label>
                      <div style={{ position: 'relative' }}>
                        <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                        <input
                          type="password"
                          placeholder="Enter New Password"
                          value={vNewPassword}
                          onChange={(e) => setVNewPassword(e.target.value)}
                          className="custom-input"
                          style={{ paddingLeft: '38px', width: '100%', height: '38px', boxSizing: 'border-box' }}
                        />
                      </div>
                    </div>

                    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
                      <label style={{ fontSize: '0.75rem', fontWeight: 600, color: 'var(--text-secondary)' }}>Confirm New Password</label>
                      <div style={{ position: 'relative' }}>
                        <Lock size={16} style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)' }} />
                        <input
                          type="password"
                          placeholder="Confirm New Password"
                          value={vConfirmNewPassword}
                          onChange={(e) => setVConfirmNewPassword(e.target.value)}
                          className="custom-input"
                          style={{ paddingLeft: '38px', width: '100%', height: '38px', boxSizing: 'border-box' }}
                        />
                      </div>
                    </div>

                    {vPasswordChangeError && (
                      <div style={{
                        color: 'var(--color-error)',
                        fontSize: '0.8rem',
                        backgroundColor: 'rgba(239, 68, 68, 0.1)',
                        padding: '10px',
                        borderRadius: 'var(--radius-sm)',
                        border: '1px solid rgba(239, 68, 68, 0.2)',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '6px'
                      }}>
                        <AlertTriangle size={14} />
                        <span>{vPasswordChangeError}</span>
                      </div>
                    )}

                    <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '1rem' }}>
                      <button
                        type="button"
                        onClick={() => {
                          setShowChangePasswordModal(false);
                          setVCurrentPassword('');
                          setVNewPassword('');
                          setVConfirmNewPassword('');
                          setVPasswordChangeError('');
                        }}
                        className="pg-btn"
                        style={{
                          backgroundColor: 'transparent',
                          border: '1px solid var(--border-color)',
                          color: 'var(--text-secondary)'
                        }}
                      >
                        Cancel
                      </button>
                      <button
                        type="submit"
                        className="pg-btn"
                        style={{
                          backgroundColor: 'var(--color-primary)',
                          color: '#14210f',
                          border: 'none',
                          fontWeight: 'bold'
                        }}
                      >
                        Change Password
                      </button>
                    </div>
                  </form>
                </div>
              </div>
            )}
          </>
        )}

        {/* Tab 5: Database Sync View (SA only) */}
        {activeTab === 'sync' && currentUser && currentUser.type === 'SA' && (
          <>
            <div className="card-title-row" style={{ borderBottom: '1px solid var(--border-color)', paddingBottom: '1.25rem', marginBottom: '1.5rem' }}>
              <div>
                <h2>Database Synchronization</h2>
                <p style={{ color: 'var(--text-secondary)', fontSize: '0.85rem', marginTop: '0.2rem' }}>
                  Upload Excel (.xlsx/.xls) or CSV files to synchronize financial datasets with Supabase.
                </p>
              </div>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem', maxWidth: '800px' }}>
              {/* Target Table Selector */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                <label style={{ fontSize: '0.9rem', fontWeight: 600, color: 'var(--text-primary)' }}>1. Select Target Database Table</label>
                <select
                  className="custom-select"
                  value={syncTable}
                  onChange={(e) => {
                    setSyncTable(e.target.value);
                    setSyncFile(null);
                    setSyncHeaders([]);
                    setParsedRows([]);
                    setColumnMapping({});
                    setSyncProgress('');
                    setSyncError('');
                    setSyncSuccess(false);
                    setFileInputKey(Date.now());
                  }}
                  style={{ maxWidth: '300px', height: '38px' }}
                >
                  <option value="Budget">Budget (public.Budget)</option>
                  <option value="e-Lekha">e-Lekha (public.e-Lekha)</option>
                </select>
              </div>

              {/* File Upload Selector */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                <label style={{ fontSize: '0.9rem', fontWeight: 600, color: 'var(--text-primary)' }}>2. Choose File (Excel .xlsx / .xls or CSV)</label>
                <input
                  key={fileInputKey}
                  type="file"
                  accept=".xlsx, .xls, .csv"
                  onChange={handleFileChange}
                  className="custom-input"
                  style={{
                    maxWidth: '400px',
                    padding: '8px',
                    border: '1px dashed var(--border-color)',
                    backgroundColor: 'var(--bg-input)',
                    height: 'auto'
                  }}
                />
              </div>

              {/* Select Report Date */}
              {syncFile && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                  <label style={{ fontSize: '0.9rem', fontWeight: 600, color: 'var(--text-primary)' }}>3. Select Report Date</label>
                  <input
                    type="date"
                    value={syncReportDate}
                    onChange={(e) => setSyncReportDate(e.target.value)}
                    className="custom-input"
                    required
                    style={{
                      maxWidth: '300px',
                      padding: '8px',
                      backgroundColor: 'var(--bg-input)',
                      color: 'var(--text-primary)',
                      border: '1px solid var(--border-color)',
                      borderRadius: 'var(--radius-sm)',
                    }}
                  />
                </div>
              )}

              {/* Mappings and Preview */}
              {syncFile && syncHeaders.length > 0 && (
                <div style={{
                  backgroundColor: 'var(--bg-input)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 'var(--radius-sm)',
                  padding: '20px',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '15px'
                }}>
                  <h3 style={{ fontSize: '1rem', fontWeight: 600, color: 'var(--text-primary)', borderBottom: '1px solid var(--border-color)', paddingBottom: '8px' }}>
                    4. Match Column Headings (Destination &harr; Uploaded File)
                  </h3>
                  <p style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>
                    Verify how columns from your file align with Supabase fields. Remap headers using the dropdowns if necessary.
                  </p>

                  <div className="table-wrapper" style={{ maxHeight: '350px', overflowY: 'auto' }}>
                    <table className="premium-table" style={{ fontSize: '0.85rem' }}>
                      <thead>
                        <tr>
                          <th>Destination Database Field</th>
                          <th>Uploaded File Column Header</th>
                        </tr>
                      </thead>
                      <tbody>
                        {Object.keys(columnMapping).map((dbField) => (
                          <tr key={dbField}>
                            <td style={{ fontWeight: 600, color: 'var(--text-primary)' }}>{dbField}</td>
                            <td>
                              <select
                                className="custom-select"
                                value={columnMapping[dbField]}
                                onChange={(e) => {
                                  const selectedVal = e.target.value;
                                  setColumnMapping(prev => ({
                                    ...prev,
                                    [dbField]: selectedVal
                                  }));
                                }}
                                style={{ width: '100%', height: '32px', minWidth: '180px' }}
                              >
                                <option value="">-- Don't Import / Skip --</option>
                                {syncHeaders.map(h => (
                                  <option key={h} value={h}>{h}</option>
                                ))}
                              </select>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  {/* Sync Mode Option */}
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', marginTop: '10px', borderTop: '1px solid var(--border-color)', paddingTop: '15px' }}>
                    <label style={{ fontSize: '0.9rem', fontWeight: 600, color: 'var(--text-primary)' }}>5. Select Synchronization Mode</label>
                    <div style={{ display: 'flex', gap: '20px', alignItems: 'center', flexWrap: 'wrap' }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '0.85rem' }}>
                        <input
                          type="radio"
                          name="syncMode"
                          value="append"
                          checked={syncMode === 'append'}
                          onChange={(e) => setSyncMode(e.target.value)}
                        />
                        <span><strong>Add at last (Append)</strong> — Add new records without changing existing data</span>
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', fontSize: '0.85rem' }}>
                        <input
                          type="radio"
                          name="syncMode"
                          value="replace"
                          checked={syncMode === 'replace'}
                          onChange={(e) => setSyncMode(e.target.value)}
                        />
                        <span style={{ color: 'var(--color-warning)' }}><strong>Replace entire data (Overwrite)</strong> — Erase existing table rows and upload fresh</span>
                      </label>
                    </div>
                  </div>

                  {/* Action Sync Button */}
                  <div style={{ marginTop: '15px', display: 'flex', alignItems: 'center', gap: '15px' }}>
                    <button
                      onClick={handleStartSync}
                      disabled={isSyncing}
                      className="pg-btn"
                      style={{
                        backgroundColor: 'var(--color-primary)',
                        color: '#14210f',
                        border: 'none',
                        fontWeight: 'bold',
                        height: '42px',
                        padding: '0 2rem',
                        opacity: isSyncing ? 0.7 : 1
                      }}
                    >
                      {isSyncing ? 'Uploading & Syncing...' : 'Upload and Save to Supabase'}
                    </button>

                    {isSyncing && (
                      <div className="spinner" style={{ width: '20px', height: '20px', border: '2px solid rgba(255,255,255,0.1)', borderTopColor: 'var(--color-primary)' }}></div>
                    )}
                  </div>
                </div>
              )}

              {/* Database Sync Overlay Modal (centered popup) */}
              {(isSyncing || !!syncError || syncSuccess) && (
                <div style={{
                  position: 'fixed',
                  top: 0,
                  left: 0,
                  right: 0,
                  bottom: 0,
                  backgroundColor: 'rgba(0, 0, 0, 0.75)',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  zIndex: 10000,
                  padding: '20px'
                }}>
                  <div style={{
                    backgroundColor: 'var(--bg-card)',
                    border: '1px solid var(--border-color)',
                    borderRadius: 'var(--radius-lg)',
                    width: '100%',
                    maxWidth: '450px',
                    padding: '30px',
                    boxShadow: 'var(--shadow-premium)',
                    textAlign: 'center',
                    display: 'flex',
                    flexDirection: 'column',
                    alignItems: 'center',
                    gap: '20px'
                  }}>
                    {isSyncing && (
                      <>
                        <div className="spinner" style={{ width: '40px', height: '40px', border: '3px solid rgba(255,255,255,0.1)', borderTopColor: 'var(--color-primary)' }}></div>
                        <h3 style={{ fontSize: '1.2rem', fontWeight: 'bold' }}>Synchronizing Database</h3>
                        <p style={{ fontSize: '0.9rem', color: 'var(--text-secondary)' }}>{syncProgress}</p>
                      </>
                    )}

                    {syncError && (
                      <>
                        <AlertTriangle size={48} style={{ color: 'var(--color-error)' }} />
                        <h3 style={{ fontSize: '1.2rem', fontWeight: 'bold', color: 'var(--color-error)' }}>Sync Failed</h3>
                        <p style={{ fontSize: '0.9rem', color: 'var(--text-secondary)', wordBreak: 'break-word' }}>{syncError}</p>
                        <button
                          onClick={() => {
                            setSyncError('');
                            setIsSyncing(false);
                            setSyncProgress('');
                          }}
                          className="pg-btn"
                          style={{
                            backgroundColor: 'var(--color-primary)',
                            color: '#14210f',
                            border: 'none',
                            fontWeight: 'bold',
                            width: '100%',
                            height: '38px',
                            marginTop: '10px'
                          }}
                        >
                          Close
                        </button>
                      </>
                    )}

                    {syncSuccess && (
                      <>
                        <CheckCircle size={48} style={{ color: 'var(--color-success)' }} />
                        <h3 style={{ fontSize: '1.2rem', fontWeight: 'bold', color: 'var(--color-success)' }}>Data Saved</h3>
                        <p style={{ fontSize: '0.9rem', color: 'var(--text-secondary)' }}>The financial records have been successfully saved to Supabase.</p>
                        <button
                          onClick={() => {
                            setSyncSuccess(false);
                            setSyncProgress('');
                            window.location.reload();
                          }}
                          className="pg-btn"
                          style={{
                            backgroundColor: 'var(--color-success)',
                            color: 'white',
                            border: 'none',
                            fontWeight: 'bold',
                            width: '100%',
                            height: '38px',
                            marginTop: '10px'
                          }}
                        >
                          OK
                        </button>
                      </>
                    )}
                  </div>
                </div>
              )}
            </div>
          </>
        )}

      </main>

      {/* 6. Footer */}
      <footer style={{
        display: 'flex',
        justifyContent: 'space-between',
        alignItems: 'center',
        padding: '1rem 1.5rem',
        color: 'var(--text-muted)',
        fontSize: '0.8rem',
        borderTop: '1px solid var(--border-color)',
        flexWrap: 'wrap',
        gap: '10px'
      }}>
        <div>
          CEBAR Database Dashboard • Synchronized with Supabase database (Real-time mode active)
        </div>
      </footer>
    </div>
  );
}
