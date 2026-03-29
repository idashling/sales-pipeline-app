import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { useGoogleLogin } from '@react-oauth/google';
import './index.css';

import {
  loadAccountsFromGoogleSheet,
  loadManualPipelineEntries,
  appendManualPipelineEntry,
  updateManualPipelineRow,
  deleteManualPipelineRow,
} from './lib/googleSheets';

const statusStyles = {
  Confirmed: 'bg-emerald-100 text-emerald-800 border-emerald-200',
  'In Negotiation': 'bg-sky-100 text-sky-800 border-sky-200',
  Qualified: 'bg-violet-100 text-violet-800 border-violet-200',
  Unqualified: 'bg-slate-100 text-slate-700 border-slate-200',
  Cancelled: 'bg-rose-100 text-rose-800 border-rose-200',
};

const statusDotStyles = {
  Confirmed: 'bg-emerald-500',
  'In Negotiation': 'bg-sky-500',
  Qualified: 'bg-violet-500',
  Unqualified: 'bg-slate-500',
  Cancelled: 'bg-rose-500',
};

const ADD_FORM_REQUIRED_MSG = 'This field is required';

function validateManualAddForm(form) {
  const errors = {};
  if (!form.customerName.trim()) errors.customerName = ADD_FORM_REQUIRED_MSG;
  const arrRaw = form.arrEstimated;
  if (arrRaw === '' || arrRaw == null || String(arrRaw).trim() === '') {
    errors.arrEstimated = ADD_FORM_REQUIRED_MSG;
  } else if (!Number.isFinite(Number(arrRaw))) {
    errors.arrEstimated = ADD_FORM_REQUIRED_MSG;
  }
  if (!form.renewalDate || !String(form.renewalDate).trim()) {
    errors.renewalDate = ADD_FORM_REQUIRED_MSG;
  }
  if (!form.stage || !String(form.stage).trim()) {
    errors.stage = ADD_FORM_REQUIRED_MSG;
  }
  if (!form.productClass.trim()) errors.productClass = ADD_FORM_REQUIRED_MSG;
  if (!form.serviceType.trim()) errors.serviceType = ADD_FORM_REQUIRED_MSG;
  if (!form.accountOwner.trim()) errors.accountOwner = ADD_FORM_REQUIRED_MSG;
  return errors;
}

function renewalDateForDateInput(dateStr) {
  if (!dateStr) return '';
  const d = new Date(String(dateStr).trim());
  if (Number.isNaN(d.getTime())) return '';
  return d.toISOString().slice(0, 10);
}

const EMPTY_MANUAL_ADD_FORM = {
  customerName: '',
  arrEstimated: '',
  renewalDate: '',
  stage: 'In Negotiation',
  productClass: '',
  serviceType: '',
  notes: '',
  accountOwner: '',
};

const STATUS_PRIORITY = {
  Cancelled: 4,
  Unqualified: 3,
  Qualified: 2,
  'In Negotiation': 1,
  Confirmed: 0,
};

/** Stages that count as "open" (not Closed Won / not Closed Lost) for the Open filter. */
const OPEN_PIPELINE_STATUSES = ['In Negotiation', 'Qualified', 'Unqualified'];

/**
 * selectedStatuses: subset of Open, Closed Won, In Negotiation, Qualified, Unqualified, Cancelled
 * (Pipeline tab has no Cancelled chip; empty array = show all allowed opps for the current view).
 * oppStatus: Confirmed, In Negotiation, Qualified, Unqualified, Cancelled (internal).
 */
function opportunityMatchesStatusFilters(oppStatus, selectedStatuses) {
  if (!selectedStatuses || selectedStatuses.length === 0) return true;

  const hasOpen = selectedStatuses.includes('Open');
  const openPicks = selectedStatuses.filter((s) => OPEN_PIPELINE_STATUSES.includes(s));
  const openAllow = hasOpen
    ? openPicks.length > 0
      ? openPicks
      : OPEN_PIPELINE_STATUSES
    : null;

  let matches = false;

  if (selectedStatuses.includes('Closed Won') && oppStatus === 'Confirmed') matches = true;
  if (selectedStatuses.includes('Cancelled') && oppStatus === 'Cancelled') matches = true;

  if (hasOpen) {
    if (openAllow && openAllow.includes(oppStatus)) matches = true;
  } else {
    for (const s of OPEN_PIPELINE_STATUSES) {
      if (selectedStatuses.includes(s) && oppStatus === s) matches = true;
    }
  }

  return matches;
}

function getStatusFilteredOpportunities(quarterFilteredOpps, selectedStatuses) {
  if (!selectedStatuses || selectedStatuses.length === 0) return quarterFilteredOpps;
  return quarterFilteredOpps.filter((o) =>
    opportunityMatchesStatusFilters(o.status, selectedStatuses)
  );
}

/** Table/badge label for internal status (Confirmed → Closed Won). */
function displayStatusLabel(status) {
  if (status === 'Confirmed') return 'Closed Won';
  return status;
}

const HEALTH_ORDER = { Overdue: 4, Critical: 3, 'Needs Attention': 2, Healthy: 1 };

const HEALTH_LABELS = {
  Healthy: '🟢 Healthy',
  'Needs Attention': '🟡 Needs Attention',
  Critical: '🟠 Critical',
  Overdue: '🔴 Overdue',
};

function getHealth(renewalDate, status) {
  if (status === 'Confirmed' || status === 'Cancelled') return '—';
  if (!renewalDate || typeof renewalDate !== 'string') return '—';
  const d = new Date(renewalDate.trim());
  if (Number.isNaN(d.getTime())) return '—';
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  d.setHours(0, 0, 0, 0);
  const daysToRenewal = Math.floor((d - today) / (24 * 60 * 60 * 1000));
  if (daysToRenewal > 90) return 'Healthy';
  if (daysToRenewal >= 31) return 'Needs Attention';
  if (daysToRenewal >= 0) return 'Critical';
  return 'Overdue';
}

function formatHealthDisplay(health) {
  return health === '—' ? '—' : HEALTH_LABELS[health] ?? health;
}

function getWorstHealth(opportunities) {
  let worst = null;
  let worstOrder = 0;
  for (const o of opportunities) {
    const h = getHealth(o.renewalDate, o.status);
    if (h !== '—' && HEALTH_ORDER[h] > worstOrder) {
      worstOrder = HEALTH_ORDER[h];
      worst = h;
    }
  }
  return worst ?? '—';
}

function renewalDateToTs(str) {
  if (!str || typeof str !== 'string') return 0;
  const d = new Date(str.trim());
  return Number.isNaN(d.getTime()) ? 0 : d.getTime();
}

/** Parent-row sort keys — uses tableMatchingOpportunities (status-filtered) when present. */
function getAccountsGroupSortMeta(group, yearFilter, quarterFilter) {
  const tableOpps = group.tableMatchingOpportunities;
  if (!tableOpps || tableOpps.length === 0) {
    return {
      customer: (group.customer || '').toLowerCase(),
      totalArr: 0,
      renewalTs: 0,
      quarter: '',
      owner: '',
      statusRank: -1,
      healthRank: 0,
    };
  }

  const totalArr = tableOpps.reduce((sum, o) => sum + o.arr, 0);

  const displayWorstStatus = tableOpps.reduce(
    (worst, o) =>
      (STATUS_PRIORITY[o.status] ?? -1) > (STATUS_PRIORITY[worst] ?? -1) ? o.status : worst,
    tableOpps[0].status
  );

  const withDate = tableOpps
    .filter((o) => o.renewalDate)
    .map((o) => ({ o, d: new Date(o.renewalDate) }))
    .filter((x) => !Number.isNaN(x.d.getTime()));
  let displayNearestRenewalDate = '';
  if (withDate.length === 0) displayNearestRenewalDate = quarterFilter === 'All' ? group.nearestRenewalDate || '' : '';
  else {
    withDate.sort((a, b) => a.d - b.d);
    displayNearestRenewalDate = withDate[0].o.renewalDate;
  }

  const displayHealth = getWorstHealth(tableOpps);

  const quarters = [...new Set(tableOpps.map((o) => o.quarter).filter(Boolean))];
  const quarterLabel =
    quarterFilter !== 'All'
      ? quarterFilter
      : quarters.length === 1
        ? quarters[0]
        : quarters.length
          ? 'Multiple'
          : '';

  const owners = [...new Set(tableOpps.map((o) => o.owner).filter(Boolean))];
  const ownerKey =
    owners.length === 1 ? owners[0] : owners.length > 1 ? 'Multiple owners' : '';

  return {
    customer: (group.customer || '').toLowerCase(),
    totalArr,
    renewalTs: renewalDateToTs(displayNearestRenewalDate),
    quarter: quarterLabel.toLowerCase(),
    owner: ownerKey.toLowerCase(),
    statusRank: STATUS_PRIORITY[displayWorstStatus] ?? -1,
    healthRank: displayHealth === '—' ? 0 : HEALTH_ORDER[displayHealth] ?? 0,
  };
}

function compareAccountsGroups(a, b, field, direction, yearFilter, quarterFilter) {
  const ma = getAccountsGroupSortMeta(a, yearFilter, quarterFilter);
  const mb = getAccountsGroupSortMeta(b, yearFilter, quarterFilter);
  let cmp = 0;
  switch (field) {
    case 'customer':
      cmp = ma.customer.localeCompare(mb.customer);
      break;
    case 'arr':
      cmp = ma.totalArr - mb.totalArr;
      break;
    case 'renewal':
      cmp = ma.renewalTs - mb.renewalTs;
      break;
    case 'quarter':
      cmp = ma.quarter.localeCompare(mb.quarter);
      break;
    case 'owner':
      cmp = ma.owner.localeCompare(mb.owner);
      break;
    case 'status':
      cmp = ma.statusRank - mb.statusRank;
      break;
    case 'health':
      cmp = ma.healthRank - mb.healthRank;
      break;
    default:
      cmp = ma.totalArr - mb.totalArr;
  }
  return direction === 'asc' ? cmp : -cmp;
}

function compareCancellationGroups(a, b, field, direction) {
  let cmp = 0;
  switch (field) {
    case 'class':
      cmp = String(a.class || '')
        .toLowerCase()
        .localeCompare(String(b.class || '').toLowerCase());
      break;
    case 'customer':
      cmp = String(a.customer || '')
        .toLowerCase()
        .localeCompare(String(b.customer || '').toLowerCase());
      break;
    case 'arr':
      cmp = a.totalArr - b.totalArr;
      break;
    case 'renewal':
      cmp = renewalDateToTs(a.earliestRenewalDate) - renewalDateToTs(b.earliestRenewalDate);
      break;
    case 'owner':
      cmp = String(a.owner || '')
        .toLowerCase()
        .localeCompare(String(b.owner || '').toLowerCase());
      break;
    default:
      cmp = a.totalArr - b.totalArr;
  }
  return direction === 'asc' ? cmp : -cmp;
}

function isSafeExternalUrl(href) {
  if (!href || typeof href !== 'string') return false;
  const t = href.trim();
  if (!t) return false;
  try {
    const u = new URL(t);
    return u.protocol === 'http:' || u.protocol === 'https:';
  } catch {
    return false;
  }
}

/** e.g. "4:31 PM 3/23/2026" for dashboard subtitle */
function formatDashboardHeaderTimestamp(d) {
  const time = d.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' });
  const date = d.toLocaleDateString('en-US', {
    month: 'numeric',
    day: 'numeric',
    year: 'numeric',
  });
  return `${time} ${date}`;
}

const DEFAULT_ACCOUNTS_TABLE_SORT = { field: 'arr', direction: 'desc' };

function formatCurrency(amount) {
  return new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'USD',
    maximumFractionDigits: 0,
  }).format(amount);
}

/**
 * Calendar year for filtering. ISO dates YYYY-MM-DD use the date as written (not local TZ),
 * so renewal 2026-01-01 stays year 2026 (manual pipeline date inputs).
 */
function getYearFromDate(dateStr) {
  if (dateStr == null || dateStr === '') return '';
  const s = String(dateStr).trim();
  if (!s) return '';
  const isoDate = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (isoDate) return isoDate[1];
  const d = new Date(s);
  if (Number.isNaN(d.getTime())) return '';
  return String(d.getFullYear());
}

function getQuarterFromDate(dateStr) {
  if (dateStr == null || dateStr === '') return '';
  const s = String(dateStr).trim();
  if (!s) return '';
  const isoDate = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (isoDate) {
    const y = Number(isoDate[1]);
    const m = Number(isoDate[2]) - 1;
    const q = Math.floor(m / 3) + 1;
    return `Q${q} ${y}`;
  }
  const d = new Date(s);
  if (Number.isNaN(d.getTime())) return '';
  const month = d.getMonth();
  const year = d.getFullYear();
  const q = Math.floor(month / 3) + 1;
  return `Q${q} ${year}`;
}

function ownersMatchForFilters(a, b) {
  return (
    String(a ?? '')
      .trim()
      .replace(/\s+/g, ' ')
      .toLowerCase() ===
    String(b ?? '')
      .trim()
      .replace(/\s+/g, ' ')
      .toLowerCase()
  );
}

function getCurrentQuarter() {
  const now = new Date();
  const q = Math.floor(now.getMonth() / 3) + 1;
  return `Q${q} ${now.getFullYear()}`;
}

const VIEW_MODES = {
  /** Pipeline tab (excludes Cancelled in base data; status chips refine further). */
  active: 'active',
  full: 'full',
  cancellations: 'cancellations',
};

/** Stable empty selection: Cancellation Tracker has no status chips (show all cancelled rows). */
const CANCELLATION_TAB_STATUS_SELECTION = [];

const getQuotaStorageKey = (owner) => `pipeline-quota-${owner}`;

function App() {
  const [viewMode, setViewMode] = useState(VIEW_MODES.active);

  const [activeYear, setActiveYear] = useState('2026');
  const [activeQuarter, setActiveQuarter] = useState('All');
  const [activeClass, setActiveClass] = useState('All');
  const [activeStatusSelected, setActiveStatusSelected] = useState([]);

  const [fullYear, setFullYear] = useState('2026');
  const [fullQuarter, setFullQuarter] = useState('All');
  const [fullClass, setFullClass] = useState('All');
  const [fullStatusSelected, setFullStatusSelected] = useState([]);

  const [cancelYear, setCancelYear] = useState('2026');
  const [cancelQuarter, setCancelQuarter] = useState('All');
  const [cancelClass, setCancelClass] = useState('All');

  const [activeHealthFilter, setActiveHealthFilter] = useState('All');
  const [fullHealthFilter, setFullHealthFilter] = useState('All');

  const yearFilter =
    viewMode === VIEW_MODES.active
      ? activeYear
      : viewMode === VIEW_MODES.full
        ? fullYear
        : cancelYear;
  const quarterFilter =
    viewMode === VIEW_MODES.active
      ? activeQuarter
      : viewMode === VIEW_MODES.full
        ? fullQuarter
        : cancelQuarter;
  const classFilter =
    viewMode === VIEW_MODES.active
      ? activeClass
      : viewMode === VIEW_MODES.full
        ? fullClass
        : cancelClass;
  const selectedStatuses =
    viewMode === VIEW_MODES.active
      ? activeStatusSelected
      : viewMode === VIEW_MODES.full
        ? fullStatusSelected
        : CANCELLATION_TAB_STATUS_SELECTION;
  const healthFilter =
    viewMode === VIEW_MODES.cancellations ? 'All' : viewMode === VIEW_MODES.active ? activeHealthFilter : fullHealthFilter;

  const setQuarterFilter = (value) => {
    if (viewMode === VIEW_MODES.active) setActiveQuarter(value);
    else if (viewMode === VIEW_MODES.full) setFullQuarter(value);
    else setCancelQuarter(value);
  };
  const setYearFilter = (value) => {
    if (viewMode === VIEW_MODES.active) {
      setActiveYear(value);
      setActiveQuarter('All');
    } else if (viewMode === VIEW_MODES.full) {
      setFullYear(value);
      setFullQuarter('All');
    } else {
      setCancelYear(value);
      setCancelQuarter('All');
    }
  };
  const setClassFilter = (value) => {
    if (viewMode === VIEW_MODES.active) setActiveClass(value);
    else if (viewMode === VIEW_MODES.full) setFullClass(value);
    else setCancelClass(value);
  };
  const toggleStatusSelection = (status) => {
    if (viewMode === VIEW_MODES.cancellations) return;
    const setter =
      viewMode === VIEW_MODES.active ? setActiveStatusSelected : setFullStatusSelected;
    setter((prev) =>
      prev.includes(status) ? prev.filter((s) => s !== status) : [...prev, status]
    );
  };
  const setHealthFilter = (value) => {
    if (viewMode === VIEW_MODES.active) setActiveHealthFilter(value);
    else setFullHealthFilter(value);
  };

  const [accounts, setAccounts] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [lastUpdated, setLastUpdated] = useState(null);

  const [currentUser, setCurrentUser] = useState('All');
  const [quotaInput, setQuotaInput] = useState('');

  useEffect(() => {
    if (currentUser === 'All') setQuotaInput('');
    else {
      try {
        setQuotaInput(typeof localStorage !== 'undefined' ? (localStorage.getItem(getQuotaStorageKey(currentUser)) || '') : '');
      } catch {
        setQuotaInput('');
      }
    }
  }, [currentUser]);

  const saveQuota = useCallback(
    (value) => {
      const trimmed = String(value).trim();
      if (currentUser !== 'All') {
        try {
          if (typeof localStorage !== 'undefined') localStorage.setItem(getQuotaStorageKey(currentUser), trimmed);
        } catch { /* ignore */ }
      }
    },
    [currentUser]
  );
  const [googleAccessToken, setGoogleAccessToken] = useState('');
  const [googleUser, setGoogleUser] = useState(null);
  const [manualEntries, setManualEntries] = useState([]);
  const [manualLoading, setManualLoading] = useState(true);
  const [manualError, setManualError] = useState('');
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [pendingOpenAddModal, setPendingOpenAddModal] = useState(false);
  const [addFormFieldErrors, setAddFormFieldErrors] = useState({});
  const [addSubmitting, setAddSubmitting] = useState(false);
  const [editingManualSheetRow, setEditingManualSheetRow] = useState(null);
  const [manualEditPreserve, setManualEditPreserve] = useState({ created: '', createdBy: '' });
  const [addForm, setAddForm] = useState(() => ({ ...EMPTY_MANUAL_ADD_FORM }));

  const addModalWasOpenRef = useRef(false);
  const pendingManualActionRef = useRef(null);

  useEffect(() => {
    let alive = true;

    async function refresh() {
      try {
        setError('');
        const controller = new AbortController();
        const data = await loadAccountsFromGoogleSheet({
          signal: controller.signal,
        });
        if (!alive) return;
        setAccounts(data.accounts);
        setLastUpdated(new Date());
      } catch (e) {
        if (!alive) return;
        setError(e instanceof Error ? e.message : String(e));
      } finally {
        if (!alive) return;
        setLoading(false);
      }
    }

    refresh();
    const id = setInterval(refresh, 60_000);
    return () => {
      alive = false;
      clearInterval(id);
    };
  }, []);

  const refreshManual = useCallback(async () => {
    setManualError('');
    try {
      const data = await loadManualPipelineEntries();
      setManualEntries(data);
    } catch (e) {
      setManualEntries([]);
      setManualError(e instanceof Error ? e.message : String(e));
    } finally {
      setManualLoading(false);
    }
  }, []);

  const googleLogin = useGoogleLogin({
    scope: 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/userinfo.email https://www.googleapis.com/auth/userinfo.profile',
    onSuccess: async (tokenResponse) => {
      setGoogleAccessToken(tokenResponse.access_token);
      try {
        const res = await fetch('https://www.googleapis.com/oauth2/v2/userinfo', {
          headers: { Authorization: `Bearer ${tokenResponse.access_token}` },
        });
        if (res.ok) {
          const profile = await res.json();
          setGoogleUser({
            name: profile.name || profile.email || 'User',
            email: profile.email || '',
            picture: profile.picture || null,
          });
        }
      } catch {
        setGoogleUser({ name: 'User', email: '', picture: null });
      }
    },
    onError: (err) => {
      setPendingOpenAddModal(false);
      pendingManualActionRef.current = null;
      setManualError(err?.error_description || err?.error || 'Google sign-in failed');
    },
  });

  const googleSignOut = useCallback(() => {
    setGoogleAccessToken('');
    setGoogleUser(null);
    setManualError('');
    setPendingOpenAddModal(false);
    pendingManualActionRef.current = null;
    setAddModalOpen(false);
    setEditingManualSheetRow(null);
    setManualEditPreserve({ created: '', createdBy: '' });
  }, []);

  useEffect(() => {
    let alive = true;
    const load = () => {
      setManualLoading(true);
      loadManualPipelineEntries()
        .then((data) => {
          if (alive) {
            setManualEntries(data);
            setManualError('');
          }
        })
        .catch((e) => {
          if (alive) {
            setManualEntries([]);
            setManualError(e instanceof Error ? e.message : String(e));
          }
        })
        .finally(() => {
          if (alive) setManualLoading(false);
        });
    };
    load();
    const id = setInterval(load, 60_000);
    return () => {
      alive = false;
      clearInterval(id);
    };
  }, []);

  useEffect(() => {
    if (pendingOpenAddModal && googleAccessToken && googleUser) {
      setAddModalOpen(true);
      setPendingOpenAddModal(false);
    }
  }, [pendingOpenAddModal, googleAccessToken, googleUser]);

  const openManualEditModal = useCallback((entry) => {
    if (!entry || entry.sheetRow == null || entry.sheetRow < 2) return;
    setEditingManualSheetRow(entry.sheetRow);
    setManualEditPreserve({
      created: entry.created || new Date().toISOString(),
      createdBy: entry.createdBy || '',
    });
    setAddForm({
      customerName: entry.customerName || '',
      arrEstimated:
        entry.arrEstimated === 0 || entry.arrEstimated
          ? String(entry.arrEstimated)
          : '',
      renewalDate: renewalDateForDateInput(entry.renewalDate),
      stage: entry.stage || 'In Negotiation',
      productClass: entry.productClass || '',
      serviceType: entry.serviceType || '',
      notes: entry.notes || '',
      accountOwner: entry.accountOwner || '',
    });
    setAddFormFieldErrors({});
    setAddModalOpen(true);
  }, []);

  useEffect(() => {
    if (!googleAccessToken || !googleUser) return;
    const p = pendingManualActionRef.current;
    if (!p) return;
    pendingManualActionRef.current = null;
    if (p.type === 'delete' && p.entry?.sheetRow >= 2) {
      if (window.confirm('Are you sure you want to delete this entry?')) {
        deleteManualPipelineRow(p.entry.sheetRow, { accessToken: googleAccessToken })
          .then(() => refreshManual())
          .catch((err) => {
            setManualError(err instanceof Error ? err.message : String(err));
          });
      }
    } else if (p.type === 'edit' && p.entry) {
      openManualEditModal(p.entry);
    }
  }, [googleAccessToken, googleUser, refreshManual, openManualEditModal]);

  useEffect(() => {
    if (addModalOpen) setAddFormFieldErrors({});
  }, [addModalOpen]);

  const yearOptions = useMemo(() => {
    const fromAccounts = new Set(
      accounts.map((a) => getYearFromDate(a.renewalDate)).filter(Boolean)
    );
    manualEntries.forEach((e) => {
      const y = getYearFromDate(e.renewalDate);
      if (y) fromAccounts.add(y);
    });
    const list = Array.from(fromAccounts).sort();
    return list.length ? list : ['2026'];
  }, [accounts, manualEntries]);

  const quarterOptions = useMemo(() => {
    const fromAccounts = accounts
      .filter((a) => getYearFromDate(a.renewalDate) === yearFilter)
      .map((a) => a.quarter)
      .filter(Boolean);
    const fromManual = (manualEntries || [])
      .filter((e) => getYearFromDate(e.renewalDate) === yearFilter)
      .map((e) => getQuarterFromDate(e.renewalDate))
      .filter(Boolean);
    const values = Array.from(new Set([...fromAccounts, ...fromManual])).sort();
    return ['All', ...values];
  }, [accounts, manualEntries, yearFilter]);

  const classOptions = useMemo(() => {
    const values = Array.from(
      new Set(accounts.map((a) => a.classWise).filter(Boolean))
    ).sort();
    return ['All', ...values];
  }, [accounts]);

  const currentUserOptions = useMemo(() => {
    const fromAccounts = new Set(
      accounts
        .filter((a) => getYearFromDate(a.renewalDate) === yearFilter)
        .map((a) => a.owner)
        .filter(Boolean)
    );
    (manualEntries || []).forEach((e) => {
      if (e.accountOwner && getYearFromDate(e.renewalDate) === yearFilter) fromAccounts.add(e.accountOwner);
    });
    return ['All', ...Array.from(fromAccounts).sort()];
  }, [accounts, manualEntries, yearFilter]);

  const manualFormOwnerOptions = useMemo(
    () => currentUserOptions.filter((o) => o !== 'All'),
    [currentUserOptions]
  );

  useEffect(() => {
    if (currentUser !== 'All' && !currentUserOptions.includes(currentUser)) {
      setCurrentUser('All');
    }
  }, [yearFilter, currentUserOptions, currentUser]);

  useEffect(() => {
    if (
      addModalOpen &&
      !addModalWasOpenRef.current &&
      editingManualSheetRow == null
    ) {
      const options = manualFormOwnerOptions;
      const name = googleUser?.name?.trim() || '';
      const email = googleUser?.email?.trim() || '';
      const match =
        options.find((o) => o.toLowerCase() === name.toLowerCase()) ||
        (email ? options.find((o) => o.toLowerCase() === email.toLowerCase()) : undefined) ||
        '';
      setAddForm((f) => ({ ...f, accountOwner: match }));
    }
    addModalWasOpenRef.current = addModalOpen;
  }, [addModalOpen, manualFormOwnerOptions, googleUser, editingManualSheetRow]);

  /** Manual Pipeline table: Portfolio View owner + same year/quarter scope as the main dashboard. */
  const filteredManualEntries = useMemo(() => {
    let list = manualEntries;
    if (currentUser !== 'All') {
      const target = String(currentUser).trim().replace(/\s+/g, ' ').toLowerCase();
      list = list.filter((e) => {
        const owner = String(e.accountOwner || '')
          .trim()
          .replace(/\s+/g, ' ')
          .toLowerCase();
        return owner === target;
      });
    }
    return list.filter((e) => {
      if (getYearFromDate(e.renewalDate) !== yearFilter) return false;
      if (quarterFilter !== 'All' && getQuarterFromDate(e.renewalDate) !== quarterFilter) {
        return false;
      }
      return true;
    });
  }, [manualEntries, currentUser, yearFilter, quarterFilter]);

  const customerGroups = useMemo(() => {
    const byCustomer = new Map();

    accounts.forEach((account) => {
      const key = account.name || 'Unknown';
      let group = byCustomer.get(key);
      if (!group) {
        group = {
          id: key,
          customer: account.name || 'Unknown',
          totalArr: 0,
          nearestRenewalDate: account.renewalDate || '',
          nearestRenewalDateObj: account.renewalDate
            ? new Date(account.renewalDate)
            : null,
          worstStatus: account.status,
          worstStatusScore: STATUS_PRIORITY[account.status] ?? -1,
          accountId: account.accountId || '',
          quarters: new Set(),
          classes: new Set(),
          owners: new Set(),
          opportunities: [],
        };
        byCustomer.set(key, group);
      }

      group.opportunities.push(account);
      group.totalArr += account.arr;

      if (account.renewalDate) {
        const d = new Date(account.renewalDate);
        if (!Number.isNaN(d.getTime())) {
          if (!group.nearestRenewalDateObj || d < group.nearestRenewalDateObj) {
            group.nearestRenewalDateObj = d;
            group.nearestRenewalDate = account.renewalDate;
          }
        }
      }

      const score = STATUS_PRIORITY[account.status] ?? -1;
      if (score > group.worstStatusScore) {
        group.worstStatusScore = score;
        group.worstStatus = account.status;
      }

      if (account.accountId && !group.accountId) {
        group.accountId = account.accountId;
      }
      if (account.quarter) group.quarters.add(account.quarter);
      if (account.classWise) group.classes.add(account.classWise);
      if (account.owner) group.owners.add(account.owner);
    });

    return Array.from(byCustomer.values()).map((group) => {
      const quarters = Array.from(group.quarters);
      const classes = Array.from(group.classes);
      const owners = Array.from(group.owners);
      return {
        ...group,
        quarters,
        classes,
        owners,
        primaryQuarter:
          quarters.length === 1 ? quarters[0] : quarters.length ? 'Multiple' : '',
        primaryClass:
          classes.length === 1 ? classes[0] : classes.length ? 'Multiple' : '',
        primaryOwner:
          owners.length === 1 ? owners[0] : owners.length ? 'Multiple owners' : '',
      };
    });
  }, [accounts]);

  const viewFilteredGroups = useMemo(() => {
    return customerGroups
      .map((group) => {
        let opps =
          viewMode === VIEW_MODES.active
            ? group.opportunities.filter((o) => o.status !== 'Cancelled')
            : viewMode === VIEW_MODES.cancellations
              ? group.opportunities.filter((o) => o.status === 'Cancelled')
              : group.opportunities;
        if (opps.length === 0) return null;
        const totalArr = opps.reduce((sum, o) => sum + o.arr, 0);
        const worstStatus =
          opps.reduce(
            (worst, o) =>
              (STATUS_PRIORITY[o.status] ?? -1) > (STATUS_PRIORITY[worst] ?? -1)
                ? o.status
                : worst,
            opps[0].status
          );
        const withDate = opps
          .filter((o) => o.renewalDate)
          .map((o) => ({ o, d: new Date(o.renewalDate) }))
          .filter((x) => !Number.isNaN(x.d.getTime()));
        withDate.sort((a, b) => a.d - b.d);
        const nearestRenewalDate = withDate.length ? withDate[0].o.renewalDate : '';
        const quarters = [...new Set(opps.map((o) => o.quarter).filter(Boolean))];
        const classes = [...new Set(opps.map((o) => o.classWise).filter(Boolean))];
        const owners = [...new Set(opps.map((o) => o.owner).filter(Boolean))];
        return {
          ...group,
          opportunities: opps,
          totalArr,
          worstStatus,
          nearestRenewalDate,
          quarters,
          classes,
          owners,
          primaryQuarter:
            quarters.length === 1 ? quarters[0] : quarters.length ? 'Multiple' : '',
          primaryClass:
            classes.length === 1 ? classes[0] : classes.length ? 'Multiple' : '',
          primaryOwner:
            owners.length === 1 ? owners[0] : owners.length ? 'Multiple owners' : '',
        };
      })
      .filter(Boolean);
  }, [customerGroups, viewMode]);

  const portfolioGroupsCount = useMemo(() => {
    return viewFilteredGroups.filter((group) => {
      const yearFilteredOpps = group.opportunities.filter(
        (o) => getYearFromDate(o.renewalDate) === yearFilter
      );
      const quarterFilteredOpps =
        quarterFilter === 'All'
          ? yearFilteredOpps
          : yearFilteredOpps.filter((o) => o.quarter === quarterFilter);
      const matchesPortfolioOwner =
        currentUser === 'All' ||
        group.owners.includes(currentUser) ||
        group.primaryOwner === currentUser;
      const matchesYearAndQuarter = quarterFilteredOpps.length > 0;
      return matchesPortfolioOwner && matchesYearAndQuarter;
    }).length;
  }, [viewFilteredGroups, currentUser, quarterFilter, yearFilter]);

  /** Pipeline tab: no Cancelled chip (handled in Cancellation Tracker). */
  const PIPELINE_STATUS_FILTER_OPTIONS = [
    'Open',
    'Closed Won',
    'In Negotiation',
    'Qualified',
    'Unqualified',
  ];
  const FULL_PORTFOLIO_STATUS_FILTER_OPTIONS = [
    'Open',
    'Closed Won',
    'In Negotiation',
    'Qualified',
    'Unqualified',
    'Cancelled',
  ];

  const filteredGroups = useMemo(() => {
    const out = [];
    for (const group of viewFilteredGroups) {
      const yearFilteredOpps = group.opportunities.filter(
        (o) => getYearFromDate(o.renewalDate) === yearFilter
      );
      const quarterFilteredOpps =
        quarterFilter === 'All'
          ? yearFilteredOpps
          : yearFilteredOpps.filter((o) => o.quarter === quarterFilter);
      const tableMatchingOpportunities = getStatusFilteredOpportunities(
        quarterFilteredOpps,
        selectedStatuses
      );
      if (yearFilteredOpps.length === 0) continue;
      if (tableMatchingOpportunities.length === 0) continue;
      const matchesHealth =
        healthFilter === 'All' ||
        tableMatchingOpportunities.some(
          (o) => getHealth(o.renewalDate, o.status) === healthFilter
        );
      const matchesClass =
        classFilter === 'All' ||
        group.classes.includes(classFilter) ||
        group.primaryClass === classFilter;
      const matchesPortfolioOwner =
        currentUser === 'All' ||
        group.owners.includes(currentUser) ||
        group.primaryOwner === currentUser;
      if (!matchesHealth || !matchesClass || !matchesPortfolioOwner) continue;
      out.push({ ...group, tableMatchingOpportunities });
    }
    return out;
  }, [
    viewFilteredGroups,
    selectedStatuses,
    yearFilter,
    quarterFilter,
    healthFilter,
    classFilter,
    currentUser,
  ]);

  // Groups used for scorecard totals: filter by year/quarter/owner/class (same as table). No status/health filter.
  const groupsForScorecards = useMemo(() => {
    return customerGroups.filter((group) => {
      const yearFiltered = group.opportunities.filter(
        (o) => getYearFromDate(o.renewalDate) === yearFilter
      );
      const quarterFiltered =
        quarterFilter === 'All'
          ? yearFiltered
          : yearFiltered.filter((o) => o.quarter === quarterFilter);
      if (quarterFiltered.length === 0) return false;
      const matchesOwner =
        currentUser === 'All' ||
        group.owners.includes(currentUser) ||
        group.primaryOwner === currentUser;
      const matchesClass =
        classFilter === 'All' ||
        group.classes.includes(classFilter) ||
        group.primaryClass === classFilter;
      return matchesOwner && matchesClass;
    });
  }, [customerGroups, yearFilter, quarterFilter, currentUser, classFilter]);

  const [expandedCustomers, setExpandedCustomers] = useState([]);
  const [activeTableSort, setActiveTableSort] = useState(() => ({ ...DEFAULT_ACCOUNTS_TABLE_SORT }));
  const [fullTableSort, setFullTableSort] = useState(() => ({ ...DEFAULT_ACCOUNTS_TABLE_SORT }));
  const [cancelTableSort, setCancelTableSort] = useState(() => ({ ...DEFAULT_ACCOUNTS_TABLE_SORT }));

  const sortedFilteredGroups = useMemo(() => {
    if (viewMode === VIEW_MODES.cancellations) return [];
    const sortState =
      viewMode === VIEW_MODES.active ? activeTableSort : fullTableSort;
    const { field, direction } = sortState;
    const list = filteredGroups.slice();
    list.sort((a, b) => compareAccountsGroups(a, b, field, direction, yearFilter, quarterFilter));
    return list;
  }, [
    filteredGroups,
    viewMode,
    yearFilter,
    quarterFilter,
    activeTableSort,
    fullTableSort,
    selectedStatuses,
  ]);

  const accountsTableSortState =
    viewMode === VIEW_MODES.active ? activeTableSort : fullTableSort;

  const handleAccountsTableSort = useCallback(
    (field) => {
      if (viewMode === VIEW_MODES.cancellations) {
        setCancelTableSort((prev) => {
          if (prev.field !== field) return { field, direction: 'asc' };
          if (prev.direction === 'asc') return { field, direction: 'desc' };
          return { ...DEFAULT_ACCOUNTS_TABLE_SORT };
        });
        return;
      }
      const setter =
        viewMode === VIEW_MODES.active ? setActiveTableSort : setFullTableSort;
      setter((prev) => {
        if (prev.field !== field) return { field, direction: 'asc' };
        if (prev.direction === 'asc') return { field, direction: 'desc' };
        return { ...DEFAULT_ACCOUNTS_TABLE_SORT };
      });
    },
    [viewMode]
  );

  const toggleCustomer = (id) => {
    setExpandedCustomers((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
    );
  };

  const handleTabChange = (newMode) => {
    if (newMode === viewMode) return;
    // Persist Owner, Year, Quarter, Class, Health across tab switches (use current filter values).
    // Reset status chips for Pipeline / Full Portfolio when switching to that tab.
    if (newMode === VIEW_MODES.active) {
      setActiveYear(yearFilter);
      setActiveQuarter(quarterFilter);
      setActiveClass(classFilter);
      setActiveHealthFilter(healthFilter);
      setActiveStatusSelected([]);
    } else if (newMode === VIEW_MODES.full) {
      setFullYear(yearFilter);
      setFullQuarter(quarterFilter);
      setFullClass(classFilter);
      setFullHealthFilter(healthFilter);
      setFullStatusSelected([]);
    } else {
      setCancelYear(yearFilter);
      setCancelQuarter(quarterFilter);
      setCancelClass(classFilter);
    }
    setViewMode(newMode);
  };

  // Scorecards use groupsForScorecards (owner+year+quarter only; no status/health/class filter) so totals are consistent.
  const summary = useMemo(() => {
    if (viewMode === VIEW_MODES.cancellations) return null;
    const groups = groupsForScorecards || [];
    let totalArr = 0;
    let confirmed = 0;
    let atRisk = 0;
    let cancelled = 0;
    for (const group of groups) {
      const yearFiltered = group.opportunities.filter(
        (o) => getYearFromDate(o.renewalDate) === yearFilter
      );
      const opps =
        quarterFilter === 'All'
          ? yearFiltered
          : yearFiltered.filter((o) => o.quarter === quarterFilter);
      for (const o of opps) {
        if (classFilter !== 'All' && o.classWise !== classFilter) continue;
        if (viewMode === VIEW_MODES.active && o.status === 'Cancelled') {
          cancelled += o.arr;
        } else {
          totalArr += o.arr;
          if (o.status === 'Confirmed') confirmed += o.arr;
          else if (o.status === 'Cancelled') cancelled += o.arr;
          else atRisk += o.arr;
        }
      }
    }
    const scopeManual = (manualEntries || []).filter((e) => {
      if (currentUser !== 'All' && e.accountOwner !== currentUser) return false;
      if (getYearFromDate(e.renewalDate) !== yearFilter) return false;
      if (quarterFilter !== 'All' && getQuarterFromDate(e.renewalDate) !== quarterFilter) return false;
      if (classFilter !== 'All' && e.productClass !== classFilter) return false;
      return true;
    });
    let manualTotal = 0;
    let manualConfirmed = 0;
    let manualAtRisk = 0;
    let manualCancelled = 0;
    for (const e of scopeManual) {
      const arr = e.arrEstimated || 0;
      if (e.stage === 'Confirmed') manualConfirmed += arr;
      else if (e.stage === 'Cancelled') manualCancelled += arr;
      else manualAtRisk += arr;
    }
    manualTotal = manualConfirmed + manualAtRisk + manualCancelled;
    const manualPipelineOnly = viewMode === VIEW_MODES.active ? manualConfirmed + manualAtRisk : manualTotal;
    return {
      totalArr: totalArr + (viewMode === VIEW_MODES.active ? manualConfirmed + manualAtRisk : manualTotal),
      confirmed: confirmed + manualConfirmed,
      atRisk: atRisk + manualAtRisk,
      cancelled: cancelled + manualCancelled,
      manualTotal: manualPipelineOnly,
    };
  }, [groupsForScorecards, yearFilter, quarterFilter, classFilter, viewMode, currentUser, manualEntries]);

  const pipelineForQuota = useMemo(() => {
    if (currentUser === 'All') return 0;
    const accts = accounts || [];
    const manual = manualEntries || [];
    const sfArr = accts
      .filter((a) => {
        if (!ownersMatchForFilters(a.owner, currentUser)) return false;
        if (getYearFromDate(a.renewalDate) !== yearFilter) return false;
        if (quarterFilter !== 'All' && a.quarter !== quarterFilter) return false;
        return a.status !== 'Cancelled';
      })
      .reduce((s, a) => s + (a.arr || 0), 0);
    const manualArr = manual
      .filter((e) => {
        if (!ownersMatchForFilters(e.accountOwner, currentUser)) return false;
        if (getYearFromDate(e.renewalDate) !== yearFilter) return false;
        if (quarterFilter !== 'All' && getQuarterFromDate(e.renewalDate) !== quarterFilter) {
          return false;
        }
        return e.stage !== 'Cancelled';
      })
      .reduce((s, e) => s + (Number(e.arrEstimated) || 0), 0);
    return sfArr + manualArr;
  }, [currentUser, yearFilter, quarterFilter, accounts, manualEntries]);

  /**
   * Salesforce + Manual cancellation line items — same opportunity rows as filteredGroups.tableMatchingOpportunities
   * (year, quarter, class, owner, health) so totals and customer counts align with Full Portfolio.
   */
  const cancellationRows = useMemo(() => {
    if (viewMode !== VIEW_MODES.cancellations) return [];
    const sfRows = filteredGroups.flatMap((g) =>
      (g.tableMatchingOpportunities || []).map((o) => ({
        customer: g.customer,
        class: o.classWise || '—',
        arr: o.arr,
        renewalDate: o.renewalDate || '',
        owner: o.owner || '—',
        notes: o.notes || '—',
        cancellationAnalysisUrl: (o.cancellationAnalysisUrl || '').trim(),
        accountId: g.accountId || '',
      }))
    );
    const manualScope = manualEntries.filter((e) => {
      if (e.stage !== 'Cancelled') return false;
      if (currentUser !== 'All' && e.accountOwner !== currentUser) return false;
      if (getYearFromDate(e.renewalDate) !== yearFilter) return false;
      if (quarterFilter !== 'All' && getQuarterFromDate(e.renewalDate) !== quarterFilter) return false;
      if (classFilter !== 'All' && e.productClass !== classFilter) return false;
      return true;
    });
    const manualRows = manualScope.map((e) => ({
      customer: e.customerName || 'Unknown',
      class: e.productClass || '—',
      arr: e.arrEstimated || 0,
      renewalDate: e.renewalDate || '',
      owner: e.accountOwner || '—',
      notes: e.notes || '—',
      cancellationAnalysisUrl: '',
      accountId: '',
      fromManualPipeline: true,
    }));
    const rows = [...sfRows, ...manualRows];
    return rows.slice().sort((a, b) => b.arr - a.arr);
  }, [
    viewMode,
    filteredGroups,
    yearFilter,
    quarterFilter,
    classFilter,
    currentUser,
    manualEntries,
  ]);

  const cancellationSummary = useMemo(() => {
    if (viewMode !== VIEW_MODES.cancellations) return null;
    const allArr = cancellationRows.map((r) => r.arr);
    const total = allArr.reduce((s, v) => s + v, 0);
    const rowCount = cancellationRows.length;
    const distinctCustomers = new Set(cancellationRows.map((r) => r.customer || 'Unknown'));
    const customerCount = distinctCustomers.size;
    return {
      totalCancelledARR: total,
      count: customerCount,
      rowCount,
      largest: rowCount ? Math.max(...allArr) : 0,
      average: rowCount ? total / rowCount : 0,
    };
  }, [viewMode, cancellationRows]);

  const cancellationGroups = useMemo(() => {
    if (viewMode !== VIEW_MODES.cancellations || !cancellationRows.length) return [];
    const byCustomer = new Map();
    for (const row of cancellationRows) {
      const key = row.customer || 'Unknown';
      if (!byCustomer.has(key)) {
        byCustomer.set(key, {
          id: `cancel-${key}`,
          customer: key,
          class: row.class,
          totalArr: 0,
          earliestRenewalDate: '',
          owner: row.owner,
          notesMostRecent: row.notes || '—',
          cancellationAnalysisUrl: row.cancellationAnalysisUrl || '',
          accountId: row.accountId || '',
          opportunities: [],
        });
      }
      const g = byCustomer.get(key);
      g.totalArr += row.arr;
      if (row.accountId && !g.accountId) g.accountId = row.accountId;
      g.opportunities.push({
        arr: row.arr,
        renewalDate: row.renewalDate || '',
        owner: row.owner,
        notes: row.notes || '—',
        cancellationAnalysisUrl: row.cancellationAnalysisUrl || '',
      });
      const d = row.renewalDate ? new Date(row.renewalDate) : null;
      if (d && !Number.isNaN(d.getTime())) {
        if (!g.earliestRenewalDate) g.earliestRenewalDate = row.renewalDate;
        else if (d < new Date(g.earliestRenewalDate)) g.earliestRenewalDate = row.renewalDate;
      }
    }
    for (const g of byCustomer.values()) {
      const owners = [...new Set(g.opportunities.map((o) => o.owner).filter(Boolean))];
      g.owner = owners.length === 1 ? owners[0] : owners.length > 1 ? 'Multiple' : g.owner;
      const classes = [...new Set(cancellationRows.filter((r) => (r.customer || 'Unknown') === g.customer).map((r) => r.class))];
      g.class = classes.length === 1 ? classes[0] : classes.length > 1 ? 'Multiple' : g.class;
      const withDate = g.opportunities
        .filter((o) => o.renewalDate)
        .map((o) => ({ o, d: new Date(o.renewalDate) }))
        .filter((x) => !Number.isNaN(x.d.getTime()));
      if (withDate.length > 0) {
        withDate.sort((a, b) => b.d - a.d);
        g.notesMostRecent = withDate[0].o.notes || '—';
        g.cancellationAnalysisUrl = (withDate[0].o.cancellationAnalysisUrl || '').trim();
      }
    }
    return Array.from(byCustomer.values());
  }, [viewMode, cancellationRows]);

  const sortedCancellationGroups = useMemo(() => {
    const { field, direction } = cancelTableSort;
    const list = cancellationGroups.slice();
    list.sort((a, b) => compareCancellationGroups(a, b, field, direction));
    return list;
  }, [cancellationGroups, cancelTableSort]);

  useEffect(() => {
    if (viewMode !== VIEW_MODES.cancellations) return;
    const manualRowCount = cancellationRows.filter((r) => r.fromManualPipeline).length;
    console.log('[Cancellation Tracker] Closed Lost counts (temp debug)', {
      rawRowsBeforeCustomerGrouping: cancellationRows.length,
      rawRowsSalesforce: cancellationRows.length - manualRowCount,
      rawRowsManualPipeline: manualRowCount,
      distinctCustomersAfterGrouping: cancellationGroups.length,
    });
  }, [viewMode, cancellationRows, cancellationGroups]);

  useEffect(() => {
    if (viewMode !== VIEW_MODES.full || !selectedStatuses.includes('Cancelled')) return;
    const rawClosedLost = filteredGroups.reduce(
      (n, g) =>
        n + (g.tableMatchingOpportunities || []).filter((o) => o.status === 'Cancelled').length,
      0
    );
    console.log('[Full Portfolio · Cancelled in status filter] Closed Lost counts (temp debug)', {
      rawClosedLostRowsBeforeCustomerGrouping: rawClosedLost,
      distinctCustomersAfterGrouping: filteredGroups.length,
      selectedStatuses,
    });
  }, [viewMode, filteredGroups, selectedStatuses]);

  const clearAddFormFieldError = useCallback((key) => {
    setAddFormFieldErrors((prev) => {
      if (!prev[key]) return prev;
      const next = { ...prev };
      delete next[key];
      return next;
    });
  }, []);

  const handleAddEntry = async (e) => {
    e.preventDefault();
    const validationErrors = validateManualAddForm(addForm);
    if (Object.keys(validationErrors).length > 0) {
      setAddFormFieldErrors(validationErrors);
      return;
    }
    setAddFormFieldErrors({});
    if (!googleAccessToken || !googleUser) return;
    setAddSubmitting(true);
    const isEdit =
      editingManualSheetRow != null &&
      Number.isFinite(editingManualSheetRow) &&
      editingManualSheetRow >= 2;
    try {
      if (isEdit) {
        const preservedCreated =
          (manualEditPreserve.created || '').trim() || new Date().toISOString();
        const preservedCreatedBy =
          (manualEditPreserve.createdBy || '').trim() ||
          (googleUser.email || googleUser.name || '').trim();
        await updateManualPipelineRow(
          editingManualSheetRow,
          {
            customerName: addForm.customerName.trim(),
            arrEstimated: addForm.arrEstimated === '' ? 0 : Number(addForm.arrEstimated),
            renewalDate: addForm.renewalDate,
            stage: addForm.stage,
            productClass: addForm.productClass.trim(),
            serviceType: addForm.serviceType.trim(),
            notes: addForm.notes.trim(),
            accountOwner: addForm.accountOwner.trim(),
            created: preservedCreated,
            createdBy: preservedCreatedBy,
          },
          { accessToken: googleAccessToken }
        );
      } else {
        const createdBy = (googleUser.email || googleUser.name || '').trim();
        await appendManualPipelineEntry(
          {
            customerName: addForm.customerName.trim(),
            arrEstimated: addForm.arrEstimated === '' ? 0 : Number(addForm.arrEstimated),
            renewalDate: addForm.renewalDate,
            stage: addForm.stage,
            productClass: addForm.productClass.trim(),
            serviceType: addForm.serviceType.trim(),
            notes: addForm.notes.trim(),
            accountOwner: addForm.accountOwner.trim(),
            created: new Date().toISOString(),
            createdBy,
          },
          { accessToken: googleAccessToken }
        );
      }
      await refreshManual();
      setAddModalOpen(false);
      setEditingManualSheetRow(null);
      setManualEditPreserve({ created: '', createdBy: '' });
      setAddForm({ ...EMPTY_MANUAL_ADD_FORM });
    } catch (err) {
      setManualError(err instanceof Error ? err.message : String(err));
    } finally {
      setAddSubmitting(false);
    }
  };

  const handleClickAddEntry = () => {
    setEditingManualSheetRow(null);
    setManualEditPreserve({ created: '', createdBy: '' });
    setAddForm({ ...EMPTY_MANUAL_ADD_FORM });
    setAddFormFieldErrors({});
    pendingManualActionRef.current = null;
    setPendingOpenAddModal(false);
    if (googleAccessToken && googleUser) {
      setAddModalOpen(true);
      return;
    }
    setManualError('');
    setPendingOpenAddModal(true);
    googleLogin();
  };

  const handleManualEditClick = useCallback(
    (entry) => {
      setPendingOpenAddModal(false);
      if (googleAccessToken && googleUser) {
        openManualEditModal(entry);
        return;
      }
      setManualError('');
      pendingManualActionRef.current = { type: 'edit', entry };
      googleLogin();
    },
    [googleAccessToken, googleUser, openManualEditModal, googleLogin]
  );

  const handleManualDeleteClick = useCallback(
    (entry) => {
      if (!entry?.sheetRow || entry.sheetRow < 2) return;
      setPendingOpenAddModal(false);
      if (googleAccessToken && googleUser) {
        if (!window.confirm('Are you sure you want to delete this entry?')) return;
        deleteManualPipelineRow(entry.sheetRow, { accessToken: googleAccessToken })
          .then(() => refreshManual())
          .catch((err) => {
            setManualError(err instanceof Error ? err.message : String(err));
          });
        return;
      }
      setManualError('');
      pendingManualActionRef.current = { type: 'delete', entry };
      googleLogin();
    },
    [googleAccessToken, googleUser, googleLogin, refreshManual]
  );

  const addFieldBorderClass = (key) =>
    addFormFieldErrors[key] ? 'border-rose-500 ring-1 ring-rose-500' : 'border-slate-200';

  return (
    <div className="min-h-screen bg-slate-50">
      <div className="w-full px-[90px] py-8 max-w-[1920px] mx-auto">
        <div className="mb-4 flex flex-wrap items-center gap-3 border-b border-slate-200 pb-4">
          <span className="text-xs font-medium uppercase tracking-wide text-slate-500">
            Portfolio view
          </span>
          <select
            className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-800 shadow-sm focus:border-sky-500 focus:outline-none focus:ring-1 focus:ring-sky-500"
            value={currentUser}
            onChange={(e) => setCurrentUser(e.target.value)}
          >
            {currentUserOptions.map((opt) => (
              <option key={opt} value={opt}>
                {opt === 'All' ? 'All owners' : opt}
              </option>
            ))}
          </select>
          <span className="text-xs text-slate-500">
            {currentUser === 'All'
              ? 'Full portfolio — scorecards, accounts, and Manual Pipeline across all owners'
              : `Scorecards, accounts, and Manual Pipeline for ${currentUser}`}
          </span>
        </div>

        <header className="mb-8 flex flex-col gap-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h1 className="text-2xl font-semibold text-slate-900">
              Sales Pipeline Dashboard
            </h1>
            <p className="mt-1 text-sm text-slate-600">
              {currentUser === 'All'
                ? 'Full portfolio — monitor ARR, renewals, and account health across all owners.'
                : `Viewing portfolio for: ${currentUser}`}
            </p>
            <div className="mt-2 text-xs text-slate-500">
              {loading && !lastUpdated ? (
                <span className="text-slate-400">Loading…</span>
              ) : error ? (
                <span className="text-rose-600">Couldn&apos;t refresh data.</span>
              ) : lastUpdated ? (
                <span>
                  Updated: {formatDashboardHeaderTimestamp(lastUpdated)} · Source: Renewal ARR (NS)
                </span>
              ) : null}
            </div>
          </div>
          <div className="flex flex-1 flex-col gap-4 rounded-xl border border-slate-200 bg-white px-4 py-3 text-xs text-slate-600 shadow-sm sm:ml-6 sm:max-w-2xl sm:flex-row sm:items-start sm:justify-between">
            <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wide text-slate-500 sm:block">
              <span>Legend</span>
            </div>
            <div className="flex flex-1 flex-wrap gap-6 sm:gap-8">
              <div className="min-w-0 flex-1">
                <div className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Views & stages</div>
                <ul className="space-y-1 text-slate-700">
                  <li>
                    <span className="font-medium">Pipeline</span>
                    <span className="text-slate-600"> — Closed Won, In Negotiation, Qualified, Unqualified; excludes Cancelled.</span>
                  </li>
                  <li>
                    <span className="font-medium">Full Portfolio</span>
                    <span className="text-slate-600"> — All stages including Cancelled.</span>
                  </li>
                  <li>
                    <span className="font-medium">Cancellation Tracker</span>
                    <span className="text-slate-600"> — Cancelled (Closed Lost) only.</span>
                  </li>
                </ul>
              </div>
              <div className="min-w-0 flex-shrink-0">
                <div className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Status</div>
                <div className="space-y-1.5">
                  <div className="flex gap-2">
                    <span className="mt-0.5 text-base leading-none">🟢</span>
                    <div>
                  <div className="font-medium text-slate-800">Closed Won</div>
                  <div className="text-[11px] text-slate-500">Closed Won in Salesforce</div>
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <span className="mt-0.5 text-base leading-none">🔵</span>
                    <div>
                      <div className="font-medium text-slate-800">In Negotiation</div>
                      <div className="text-[11px] text-slate-500">Negotiation stage in Salesforce</div>
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <span className="mt-0.5 text-base leading-none">🟣</span>
                    <div>
                      <div className="font-medium text-slate-800">Qualified</div>
                      <div className="text-[11px] text-slate-500">Qualified stage, active early conversations</div>
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <span className="mt-0.5 text-base leading-none">⚫</span>
                    <div>
                      <div className="font-medium text-slate-800">Unqualified</div>
                      <div className="text-[11px] text-slate-500">Unqualified stage, conversations needed</div>
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <span className="mt-0.5 text-base leading-none">🔴</span>
                    <div>
                      <div className="font-medium text-slate-800">Cancelled</div>
                      <div className="text-[11px] text-slate-500">Closed Lost in Salesforce</div>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </header>

        <section className="mb-8 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4 w-full">
          {viewMode === VIEW_MODES.cancellations ? (
            cancellationSummary && (
              <>
                <SummaryCard
                  label="Total Cancelled ARR"
                  value={formatCurrency(cancellationSummary.totalCancelledARR)}
                />
                <SummaryCard
                  label="Customers (Cancelled)"
                  value={String(cancellationSummary.count)}
                />
                <SummaryCard
                  label="Largest Cancellation"
                  value={formatCurrency(cancellationSummary.largest)}
                  tone="danger"
                />
                <SummaryCard
                  label="Average Cancellation Size"
                  value={formatCurrency(cancellationSummary.average)}
                />
              </>
            )
          ) : summary ? (
            <>
              <SummaryCard
                label={
                  viewMode === VIEW_MODES.active
                    ? 'Total Pipeline ARR (Incl. Closed Won)'
                    : 'Total Portfolio ARR'
                }
                value={formatCurrency(summary.totalArr)}
                trend={
                  viewMode === VIEW_MODES.full
                    ? summary.manualTotal > 0
                      ? `Includes Closed Won and Closed Lost · ${formatCurrency(summary.manualTotal)} from Manual Pipeline · From Google Sheets (auto-refreshes)`
                      : 'Includes Closed Won and Closed Lost · From Google Sheets (auto-refreshes)'
                    : summary.manualTotal > 0
                      ? `Includes Closed Won · ${formatCurrency(summary.manualTotal)} from Manual Pipeline · From Google Sheets (auto-refreshes)`
                      : 'Includes Closed Won · From Google Sheets (auto-refreshes)'
                }
              />
              <SummaryCard
                label="Active ARR (excl. Closed Won + Cancelled)"
                value={formatCurrency(summary.atRisk)}
                trend="Review with account owners"
                tone="warning"
              />
              <SummaryCard
                label="Closed Won"
                value={formatCurrency(summary.confirmed)}
                trend="Closed Won (Salesforce stage)"
              />
              <SummaryCard
                label="Cancelled (Closed Lost)"
                value={formatCurrency(summary.cancelled)}
                trend="Closed Lost stage"
                tone="danger"
              />
            </>
          ) : null}
        </section>

        {currentUser !== 'All' && (
          <section className="mb-6 rounded-xl border border-slate-200 bg-white px-5 py-5 shadow-sm">
            <h3 className="text-base font-semibold text-slate-900">
              {quarterFilter === 'All'
                ? `${yearFilter} Pipeline vs Quota for ${currentUser}`
                : `${quarterFilter} Pipeline vs Quota for ${currentUser}`}
            </h3>
            <p className="mt-1 text-xs text-slate-500">
              (Includes Closed Won + Open Pipeline)
            </p>
            <div className="mt-4 grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
              <div>
                <p className="text-xs font-medium uppercase tracking-wide text-slate-500">
                  Total Pipeline ARR
                </p>
                <p className="mt-0.5 text-[11px] font-normal normal-case text-slate-500">
                  Incl. Closed Won
                </p>
                <p className="mt-1 text-xl font-semibold text-slate-900">
                  {formatCurrency(pipelineForQuota)}
                </p>
              </div>
              <div>
                <p className="text-xs font-medium uppercase tracking-wide text-slate-500">
                  Quota
                </p>
                <input
                  type="text"
                  inputMode="decimal"
                  placeholder="Enter quota amount"
                  value={quotaInput}
                  onChange={(e) => setQuotaInput(e.target.value)}
                  onBlur={(e) => saveQuota(e.target.value)}
                  className="mt-1 w-full max-w-[12rem] rounded-lg border border-slate-200 px-3 py-2 text-xl font-semibold text-slate-900 placeholder:text-slate-400 focus:border-sky-500 focus:outline-none focus:ring-1 focus:ring-sky-500"
                />
              </div>
              <div>
                <p className="text-xs font-medium uppercase tracking-wide text-slate-500">
                  Attainment %
                </p>
                <p className="mt-1 text-xl font-semibold text-slate-900">
                  {(() => {
                    const quota = Number.parseFloat(String(quotaInput).replace(/[^0-9.-]/g, '')) || 0;
                    if (quota <= 0) return '—';
                    const pct = (pipelineForQuota / quota) * 100;
                    return `${Math.round(pct)}%`;
                  })()}
                </p>
              </div>
              <div>
                <p className="text-xs font-medium uppercase tracking-wide text-slate-500">
                  Gap to quota
                </p>
                <p className="mt-1 text-xl font-semibold text-slate-900">
                  {(() => {
                    const quota = Number.parseFloat(String(quotaInput).replace(/[^0-9.-]/g, '')) || 0;
                    if (quota <= 0) return '—';
                    const gap = quota - pipelineForQuota;
                    if (gap <= 0) return `Quota exceeded by ${formatCurrency(-gap)}`;
                    return `${formatCurrency(gap)} more needed`;
                  })()}
                </p>
              </div>
            </div>
            <div className="mt-4">
              <p className="mb-1 text-xs font-medium text-slate-500">Pipeline vs Quota</p>
              <div className="h-6 w-full overflow-hidden rounded-full bg-slate-200">
                {(() => {
                  const quota = Number.parseFloat(String(quotaInput).replace(/[^0-9.-]/g, '')) || 0;
                  const pct = quota > 0 ? Math.min(100, (pipelineForQuota / quota) * 100) : 0;
                  const barColor =
                    pct >= 80 ? 'bg-emerald-500' : pct >= 50 ? 'bg-amber-500' : 'bg-rose-500';
                  return (
                    <div
                      className={`h-full rounded-full transition-all ${barColor}`}
                      style={{ width: `${pct}%` }}
                    />
                  );
                })()}
              </div>
            </div>
          </section>
        )}

        <div className="mb-6 flex border-b border-slate-200">
          {[
            { id: VIEW_MODES.active, label: 'Pipeline' },
            { id: VIEW_MODES.full, label: 'Full Portfolio' },
            { id: VIEW_MODES.cancellations, label: 'Cancellation Tracker' },
          ].map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => handleTabChange(tab.id)}
              className={`border-b-2 px-4 py-2.5 text-sm font-medium transition ${
                viewMode === tab.id
                  ? 'border-sky-500 text-sky-600'
                  : 'border-transparent text-slate-600 hover:border-slate-300 hover:text-slate-800'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        {error ? (
          <div className="mb-6 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-900">
            <div className="font-semibold">Couldn’t load Google Sheets data</div>
            <div className="mt-1 text-rose-800">{error}</div>
            <div className="mt-2 text-xs text-rose-700">
              If your sheet isn’t public, an API key alone won’t work—you’ll need
              OAuth/service-account access.
            </div>
          </div>
        ) : null}

        <section className="rounded-xl border border-slate-200 bg-white shadow-sm">
          <div className="flex flex-col items-start gap-1.5 border-b border-slate-100 px-4 py-2">
            <div className="leading-tight">
              <h2 className="text-sm font-semibold text-slate-900">
                {viewMode === VIEW_MODES.cancellations ? 'Cancellations' : 'Accounts'}
              </h2>
              <p className="mt-0 text-xs text-slate-500">
                {viewMode === VIEW_MODES.cancellations
                  ? `${cancellationGroups.length} customers shown (${cancellationRows.length} cancellation line items)${quarterFilter !== 'All' ? ` in ${quarterFilter}` : ''}`
                  : (() => {
                      const shown = filteredGroups.length;
                      const total = portfolioGroupsCount;
                      const hint =
                        total > 0 && shown < total
                          ? ` — adjust status, health, or class filters to see all ${total}`
                          : '';
                      return `${shown} of ${total} customers shown${quarterFilter !== 'All' ? ` in ${quarterFilter}` : ''}${hint}`;
                    })()}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              {viewMode !== VIEW_MODES.cancellations ? (
                <>
                  <div className="flex flex-wrap items-center gap-2">
                    {(viewMode === VIEW_MODES.active
                      ? PIPELINE_STATUS_FILTER_OPTIONS
                      : FULL_PORTFOLIO_STATUS_FILTER_OPTIONS
                    ).map((status) => {
                      const selected = selectedStatuses.includes(status);
                      return (
                        <button
                          key={status}
                          type="button"
                          onClick={() => toggleStatusSelection(status)}
                          className={`rounded-full border px-3 py-1 font-medium transition ${
                            selected
                              ? 'border-sky-500 bg-sky-100 text-sky-700'
                              : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 hover:bg-slate-50'
                          }`}
                        >
                          {status}
                        </button>
                      );
                    })}
                  </div>
                  <span className="hidden h-4 w-px bg-slate-200 sm:inline-block" />
                </>
              ) : null}

              <FilterSelect
                label="Year"
                value={yearFilter}
                onChange={setYearFilter}
                options={yearOptions}
                allLabel="All years"
              />
              <FilterSelect
                label="Quarter"
                value={quarterFilter}
                onChange={setQuarterFilter}
                options={quarterOptions}
                allLabel="All quarters"
              />
              {viewMode !== VIEW_MODES.cancellations && (
                <FilterSelect
                  label="Health"
                  value={healthFilter}
                  onChange={setHealthFilter}
                  options={['All', 'Healthy', 'Needs Attention', 'Critical', 'Overdue']}
                  allLabel="All health"
                />
              )}
              <FilterSelect
                label="Class"
                value={classFilter}
                onChange={setClassFilter}
                options={classOptions}
                allLabel="All classes"
              />
            </div>
          </div>

          {viewMode === VIEW_MODES.cancellations ? (
            <div className="min-h-0 w-full max-h-[70vh] overflow-auto px-4 pb-2 pt-1">
              <table className="w-full table-fixed divide-y divide-slate-200 text-sm [&_th]:px-2 [&_th]:py-2 [&_td]:px-2 [&_td]:py-2">
                <colgroup>
                  <col style={{ width: 80 }} />
                  <col style={{ width: 120 }} />
                  <col style={{ width: 200 }} />
                  <col style={{ width: 110 }} />
                  <col style={{ width: 120 }} />
                  <col style={{ width: 150 }} />
                  <col style={{ width: 130 }} />
                  <col style={{ width: 150 }} />
                  <col />
                </colgroup>
                <thead className="sticky top-0 z-10 bg-slate-50 shadow-sm">
                  <tr>
                    <Th className="w-[80px]"></Th>
                    <SortableTh
                      sortField="class"
                      currentField={cancelTableSort.field}
                      direction={cancelTableSort.direction}
                      onSort={handleAccountsTableSort}
                      className="w-[120px]"
                    >
                      Class
                    </SortableTh>
                    <SortableTh
                      sortField="customer"
                      currentField={cancelTableSort.field}
                      direction={cancelTableSort.direction}
                      onSort={handleAccountsTableSort}
                      className="w-[200px]"
                    >
                      Customer
                    </SortableTh>
                    <SortableTh
                      sortField="arr"
                      align="right"
                      currentField={cancelTableSort.field}
                      direction={cancelTableSort.direction}
                      onSort={handleAccountsTableSort}
                      className="w-[110px]"
                    >
                      ARR
                    </SortableTh>
                    <SortableTh
                      sortField="renewal"
                      currentField={cancelTableSort.field}
                      direction={cancelTableSort.direction}
                      onSort={handleAccountsTableSort}
                      className="w-[120px]"
                    >
                      Renewal Date
                    </SortableTh>
                    <SortableTh
                      sortField="owner"
                      currentField={cancelTableSort.field}
                      direction={cancelTableSort.direction}
                      onSort={handleAccountsTableSort}
                      className="w-[150px]"
                    >
                      Owner
                    </SortableTh>
                    <Th className="w-[130px]">SF Account</Th>
                    <Th className="w-[150px] pr-4">Cancellation Analysis</Th>
                    <Th align="center" className="min-w-0 w-auto pl-4">
                      Notes
                    </Th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 bg-white">
                  {sortedCancellationGroups.map((group) => {
                    const isExpanded = expandedCustomers.includes(group.id);
                    const isSingle = group.opportunities.length === 1;
                    const single = isSingle ? group.opportunities[0] : null;
                    if (isSingle && single) {
                      return (
                        <tr key={group.id} className="hover:bg-slate-50/80 transition-colors">
                          <Td className="w-[80px] align-top"></Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate text-slate-700" title={String(group.class)}>
                              {group.class}
                            </span>
                          </Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate font-medium text-slate-900" title={group.customer}>
                              {group.customer}
                            </span>
                          </Td>
                          <Td align="right" className="align-top">
                            <span className="tabular-nums">{formatCurrency(single.arr)}</span>
                          </Td>
                          <Td className="align-top">
                            <span className="tabular-nums text-slate-700">
                              {single.renewalDate || '—'}
                            </span>
                          </Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate text-slate-700" title={String(single.owner)}>
                              {single.owner}
                            </span>
                          </Td>
                          <Td className="align-top">
                            {group.accountId ? (
                              <a
                                href={`https://trilogy-sales.lightning.force.com/lightning/r/Account/${group.accountId}/view`}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-2.5 py-0.5 text-[11px] font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                              >
                                View Account
                              </a>
                            ) : (
                              <span className="text-xs text-slate-400">—</span>
                            )}
                          </Td>
                          <Td className="align-top pr-4">
                            {isSafeExternalUrl(group.cancellationAnalysisUrl) ? (
                              <a
                                href={group.cancellationAnalysisUrl}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-2.5 py-0.5 text-[11px] font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                              >
                                View Analysis
                              </a>
                            ) : (
                              <span className="text-xs text-slate-400">—</span>
                            )}
                          </Td>
                          <Td className="min-w-0 align-top pl-4">
                            <span className="block whitespace-normal break-words text-slate-600">
                              {single.notes}
                            </span>
                          </Td>
                        </tr>
                      );
                    }
                    return (
                      <React.Fragment key={group.id}>
                        <tr className="hover:bg-slate-50/80 transition-colors">
                          <Td className="w-[80px] align-top">
                            <button
                              type="button"
                              onClick={() => toggleCustomer(group.id)}
                              className="flex h-6 w-6 items-center justify-center rounded-full border border-slate-200 bg-white text-slate-500 hover:border-slate-300 hover:bg-slate-50"
                              aria-label={isExpanded ? 'Collapse' : 'Expand'}
                            >
                              <span
                                className={`inline-block transform text-xs transition-transform ${
                                  isExpanded ? 'rotate-90' : ''
                                }`}
                              >
                                ▶
                              </span>
                            </button>
                          </Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate text-slate-700" title={String(group.class)}>
                              {group.class}
                            </span>
                          </Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate font-medium text-slate-900" title={group.customer}>
                              {group.customer}
                            </span>
                          </Td>
                          <Td align="right" className="align-top">
                            <span className="tabular-nums">{formatCurrency(group.totalArr)}</span>
                          </Td>
                          <Td className="align-top">
                            <span className="tabular-nums text-slate-700">
                              {group.earliestRenewalDate || '—'}
                            </span>
                          </Td>
                          <Td className="min-w-0 align-top">
                            <span className="block truncate text-slate-700" title={String(group.owner)}>
                              {group.owner}
                            </span>
                          </Td>
                          <Td className="align-top">
                            {group.accountId ? (
                              <a
                                href={`https://trilogy-sales.lightning.force.com/lightning/r/Account/${group.accountId}/view`}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-2.5 py-0.5 text-[11px] font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                              >
                                View Account
                              </a>
                            ) : (
                              <span className="text-xs text-slate-400">—</span>
                            )}
                          </Td>
                          <Td className="align-top pr-4">
                            {isSafeExternalUrl(group.cancellationAnalysisUrl) ? (
                              <a
                                href={group.cancellationAnalysisUrl}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-2.5 py-0.5 text-[11px] font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                              >
                                View Analysis
                              </a>
                            ) : (
                              <span className="text-xs text-slate-400">—</span>
                            )}
                          </Td>
                          <Td className="min-w-0 align-top pl-4">
                            <span className="block whitespace-normal break-words text-slate-600">
                              {group.notesMostRecent}
                            </span>
                          </Td>
                        </tr>
                        {isExpanded &&
                          group.opportunities.map((opp, idx) => (
                            <tr
                              key={`${group.id}-${idx}`}
                              className="bg-slate-50/80 text-sm text-slate-700"
                            >
                              <Td className="align-top"></Td>
                              <Td className="align-top">
                                <span className="text-[11px] text-slate-400">—</span>
                              </Td>
                              <Td className="min-w-0 align-top">
                                <span className="block pl-6 text-[11px] text-slate-500">Opportunity</span>
                              </Td>
                              <Td align="right" className="align-top">
                                <span className="tabular-nums">{formatCurrency(opp.arr)}</span>
                              </Td>
                              <Td className="align-top">
                                <span className="tabular-nums text-slate-700">
                                  {opp.renewalDate || '—'}
                                </span>
                              </Td>
                              <Td className="min-w-0 align-top">
                                <span className="block truncate text-slate-700" title={String(opp.owner || '')}>
                                  {opp.owner || '—'}
                                </span>
                              </Td>
                              <Td className="align-top">
                                <span className="text-xs text-slate-400">—</span>
                              </Td>
                              <Td className="align-top pr-4">
                                <span className="text-xs text-slate-400">—</span>
                              </Td>
                              <Td className="min-w-0 align-top pl-4">
                                <span className="block whitespace-normal break-words pl-10 text-xs text-slate-600">
                                  {opp.notes}
                                </span>
                              </Td>
                            </tr>
                          ))}
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
              {sortedCancellationGroups.length === 0 && (
                <p className="py-4 text-center text-sm text-slate-500">
                  No cancelled accounts match the current filters.
                </p>
              )}
            </div>
          ) : (
          <>
          <div className="min-h-0 w-full max-h-[70vh] overflow-auto px-4 pb-2 pt-1">
            <table className="w-full table-fixed divide-y divide-slate-200 text-sm [&_th]:px-2 [&_th]:py-2 [&_td]:px-2 [&_td]:py-2">
              <colgroup>
                <col style={{ width: 110 }} />
                <col style={{ width: 220 }} />
                <col style={{ width: 150 }} />
                <col style={{ width: 110 }} />
                <col style={{ width: 100 }} />
                <col style={{ width: 120 }} />
                <col style={{ width: 150 }} />
                <col style={{ width: 130 }} />
                <col style={{ width: 130 }} />
                <col />
              </colgroup>
              <thead className="sticky top-0 z-10 bg-slate-50 shadow-sm">
                <tr>
                  <Th className="w-[110px]">Class</Th>
                  <SortableTh
                    sortField="customer"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[220px]"
                  >
                    Customer
                  </SortableTh>
                  <SortableTh
                    sortField="owner"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[150px]"
                  >
                    Owner
                  </SortableTh>
                  <SortableTh
                    sortField="arr"
                    align="right"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[110px]"
                  >
                    ARR
                  </SortableTh>
                  <SortableTh
                    sortField="quarter"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[100px]"
                  >
                    Quarter
                  </SortableTh>
                  <SortableTh
                    sortField="renewal"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[120px]"
                  >
                    Renewal Date
                  </SortableTh>
                  <SortableTh
                    sortField="status"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[150px]"
                  >
                    Status
                  </SortableTh>
                  <SortableTh
                    sortField="health"
                    currentField={accountsTableSortState.field}
                    direction={accountsTableSortState.direction}
                    onSort={handleAccountsTableSort}
                    className="w-[130px]"
                  >
                    Health
                  </SortableTh>
                  <Th className="w-[130px]">SF Account</Th>
                  <Th align="center" className="min-w-0 w-auto">
                    Notes
                  </Th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {sortedFilteredGroups.map((group) => {
                  const tableOpps = group.tableMatchingOpportunities || [];

                  const displayHealthSingle = (opp) => getHealth(opp.renewalDate, opp.status);
                  const displayHealthGroup =
                    tableOpps.length === 0 ? '—' : getWorstHealth(tableOpps);

                  const displayTotalArr = tableOpps.reduce((sum, o) => sum + o.arr, 0);
                  const displayWorstStatus =
                    tableOpps.length === 0
                      ? group.worstStatus
                      : tableOpps.reduce(
                          (worst, o) =>
                            (STATUS_PRIORITY[o.status] ?? -1) >
                            (STATUS_PRIORITY[worst] ?? -1)
                              ? o.status
                              : worst,
                          tableOpps[0].status
                        );
                  const displayNearestRenewalDate = (() => {
                    const withDate = tableOpps
                      .filter((o) => o.renewalDate)
                      .map((o) => ({ o, d: new Date(o.renewalDate) }))
                      .filter((x) => !Number.isNaN(x.d.getTime()));
                    if (withDate.length === 0) {
                      return quarterFilter === 'All' ? group.nearestRenewalDate || '' : '';
                    }
                    withDate.sort((a, b) => a.d - b.d);
                    return withDate[0].o.renewalDate;
                  })();

                  const visibleQuarters = [...new Set(tableOpps.map((o) => o.quarter).filter(Boolean))];
                  const displayQuarterLabel =
                    quarterFilter !== 'All'
                      ? quarterFilter
                      : visibleQuarters.length === 1
                        ? visibleQuarters[0]
                        : visibleQuarters.length
                          ? 'Multiple'
                          : '—';
                  const visibleOwners = [...new Set(tableOpps.map((o) => o.owner).filter(Boolean))];
                  const displayOwnerLabel =
                    visibleOwners.length === 1
                      ? visibleOwners[0]
                      : visibleOwners.length > 1
                        ? 'Multiple owners'
                        : '—';
                  const visibleClasses = [...new Set(tableOpps.map((o) => o.classWise).filter(Boolean))];
                  const displayClassLabel =
                    visibleClasses.length === 1
                      ? visibleClasses[0]
                      : visibleClasses.length > 1
                        ? 'Multiple'
                        : '—';

                  const isExpanded = expandedCustomers.includes(group.id);
                  const isSingle = tableOpps.length === 1;
                  const single = isSingle ? tableOpps[0] : null;

                  if (isSingle && single) {
                    return (
                      <tr key={group.id} className="hover:bg-slate-50/80 transition-colors">
                        <Td>
                          <span className="text-xs text-slate-700">
                            {single.classWise || '—'}
                          </span>
                        </Td>
                        <Td>
                          <span className="font-medium text-slate-900">
                            {group.customer}
                          </span>
                        </Td>
                        <Td>
                          <span className="text-xs text-slate-700">
                            {single.owner || '—'}
                          </span>
                        </Td>
                        <Td align="right">
                          <span className="tabular-nums">
                            {formatCurrency(single.arr)}
                          </span>
                        </Td>
                        <Td>
                          <span className="tabular-nums text-slate-700">
                            {single.quarter || '—'}
                          </span>
                        </Td>
                        <Td>
                          <span className="tabular-nums text-slate-700">
                            {single.renewalDate || '—'}
                          </span>
                        </Td>
                        <Td>
                          <span
                            className={`inline-flex items-center gap-1 rounded-full border px-2.5 py-1 text-xs font-medium ${
                              statusStyles[single.status]
                            }`}
                          >
                            <span
                              className={`h-1.5 w-1.5 rounded-full ${
                                statusDotStyles[single.status]
                              }`}
                            />
                            {displayStatusLabel(single.status)}
                          </span>
                        </Td>
                        <Td>
                          <span className="text-slate-600">
                            {formatHealthDisplay(displayHealthSingle(single))}
                          </span>
                        </Td>
                        <Td>
                          {group.accountId ? (
                            <a
                              href={`https://trilogy-sales.lightning.force.com/lightning/r/Account/${group.accountId}/view`}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-3 py-1 text-xs font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                            >
                              View Account
                            </a>
                          ) : single.opportunityId ? (
                            <a
                              href={`https://trilogy-sales.lightning.force.com/lightning/r/Opportunity/${single.opportunityId}/view`}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-3 py-1 text-xs font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                            >
                              View Opportunity
                            </a>
                          ) : (
                            <span className="text-xs text-slate-400">—</span>
                          )}
                        </Td>
                        <Td className="min-w-0 align-top">
                          <span className="block whitespace-normal break-words text-xs text-slate-600">
                            {single.notes || '—'}
                          </span>
                        </Td>
                      </tr>
                    );
                  }

                  return (
                    <React.Fragment key={group.id}>
                      <tr className="hover:bg-slate-50/80 transition-colors">
                        <Td>
                          <span className="text-xs text-slate-700">
                            {displayClassLabel}
                          </span>
                        </Td>
                        <Td>
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() => toggleCustomer(group.id)}
                              className="flex h-6 w-6 items-center justify-center rounded-full border border-slate-200 bg-white text-slate-500 hover:border-slate-300 hover:bg-slate-50"
                              aria-label={isExpanded ? 'Collapse' : 'Expand'}
                            >
                              <span
                                className={`inline-block transform text-xs transition-transform ${
                                  isExpanded ? 'rotate-90' : ''
                                }`}
                              >
                                ▶
                              </span>
                            </button>
                            <span className="font-medium text-slate-900">
                              {group.customer}
                            </span>
                          </div>
                        </Td>
                        <Td>
                          <span className="text-xs text-slate-700">
                            {displayOwnerLabel}
                          </span>
                        </Td>
                        <Td align="right">
                          <span className="tabular-nums">
                            {formatCurrency(displayTotalArr)}
                          </span>
                        </Td>
                        <Td>
                          <span className="tabular-nums text-slate-700">
                            {displayQuarterLabel}
                          </span>
                        </Td>
                        <Td>
                          <span className="tabular-nums text-slate-700">
                            {displayNearestRenewalDate || '—'}
                          </span>
                        </Td>
                        <Td>
                          <span
                            className={`inline-flex items-center gap-1 rounded-full border px-2.5 py-1 text-xs font-medium ${
                              statusStyles[displayWorstStatus]
                            }`}
                          >
                            <span
                              className={`h-1.5 w-1.5 rounded-full ${
                                statusDotStyles[displayWorstStatus]
                              }`}
                            />
                            {displayStatusLabel(displayWorstStatus)}
                          </span>
                        </Td>
                        <Td className="min-w-0 align-top">
                          <span className="text-slate-600">
                            {formatHealthDisplay(displayHealthGroup)}
                          </span>
                        </Td>
                        <Td className="min-w-0 align-top">
                          {group.accountId ? (
                            <a
                              href={`https://trilogy-sales.lightning.force.com/lightning/r/Account/${group.accountId}/view`}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="inline-flex items-center rounded-full border border-sky-500 bg-sky-50 px-3 py-1 text-xs font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-600"
                            >
                              View Account
                            </a>
                          ) : (
                            <span className="text-xs text-slate-400">
                              {tableOpps.some((o) => o.opportunityId)
                                ? `${tableOpps.length} opportunities`
                                : '—'}
                            </span>
                          )}
                        </Td>
                        <Td className="min-w-0 align-top">
                          <span className="block whitespace-normal break-words text-xs text-slate-600">
                            {tableOpps[0]?.notes || '—'}
                          </span>
                        </Td>
                      </tr>
                      {isExpanded &&
                        tableOpps.map((opportunity) => (
                          <tr
                            key={opportunity.id}
                            className="bg-slate-50/80 text-xs text-slate-700"
                          >
                            <Td>
                              <span className="pl-6 text-[11px] text-slate-500">
                                Opportunity
                              </span>
                            </Td>
                            <Td>
                              <span className="pl-10 text-xs text-slate-700">
                                {opportunity.name}
                              </span>
                            </Td>
                            <Td>
                              <span className="text-xs text-slate-700">
                                {opportunity.owner || '—'}
                              </span>
                            </Td>
                            <Td align="right">
                              <span className="tabular-nums">
                                {formatCurrency(opportunity.arr)}
                              </span>
                            </Td>
                            <Td>
                              <span className="tabular-nums text-slate-700">
                                {opportunity.quarter || '—'}
                              </span>
                            </Td>
                            <Td>
                              <span className="tabular-nums text-slate-700">
                                {opportunity.renewalDate || '—'}
                              </span>
                            </Td>
                            <Td>
                              <span
                                className={`inline-flex items-center gap-1 rounded-full border px-2 py-0.5 text-[11px] font-medium ${
                                  statusStyles[opportunity.status]
                                }`}
                              >
                                <span
                                  className={`h-1.5 w-1.5 rounded-full ${
                                    statusDotStyles[opportunity.status]
                                  }`}
                                />
                                {displayStatusLabel(opportunity.status)}
                              </span>
                            </Td>
                            <Td>
                              <span className="text-[11px] text-slate-600">
                                {formatHealthDisplay(getHealth(opportunity.renewalDate, opportunity.status))}
                              </span>
                            </Td>
                            <Td>
                              {opportunity.opportunityId ? (
                                <a
                                  href={`https://trilogy-sales.lightning.force.com/lightning/r/Opportunity/${opportunity.opportunityId}/view`}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  className="inline-flex items-center rounded-full border border-sky-400 bg-sky-50 px-2.5 py-0.5 text-[11px] font-medium text-sky-700 hover:bg-sky-100 hover:border-sky-500"
                                >
                                  View Opportunity
                                </a>
                              ) : (
                                <span className="text-[11px] text-slate-400">
                                  —
                                </span>
                              )}
                            </Td>
                            <Td className="min-w-0 align-top">
                              <span className="block whitespace-normal break-words text-[11px] text-slate-600">
                                {opportunity.notes || '—'}
                              </span>
                            </Td>
                          </tr>
                        ))}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
          </>
          )}
        </section>

        <section className="mt-10 rounded-xl border border-slate-200 bg-white shadow-sm">
          <div className="flex flex-col gap-4 border-b border-slate-100 px-4 py-4 sm:flex-row sm:items-center sm:justify-between">
            <div className="flex flex-wrap items-center gap-3">
              <div>
                <h2 className="text-sm font-semibold text-slate-900">Manual Pipeline</h2>
                <p className="mt-1 text-xs text-slate-500">
                  {currentUser === 'All'
                    ? 'Manual Pipeline entries for all owners'
                    : `Manual Pipeline entries for ${currentUser}`}
                  {' · '}
                  {manualLoading ? 'Loading…' : `${filteredManualEntries.length} entries`}
                </p>
              </div>
              {googleAccessToken && googleUser && (
                <div className="flex items-center gap-2 rounded-lg border border-slate-200 bg-slate-50/80 px-3 py-1.5">
                  {googleUser.picture ? (
                    <img
                      src={googleUser.picture}
                      alt=""
                      className="h-7 w-7 rounded-full"
                    />
                  ) : (
                    <span className="flex h-7 w-7 items-center justify-center rounded-full bg-sky-100 text-xs font-medium text-sky-700">
                      {googleUser.name.charAt(0)}
                    </span>
                  )}
                  <span className="text-sm font-medium text-slate-700">{googleUser.name}</span>
                  <button
                    type="button"
                    onClick={googleSignOut}
                    className="ml-1 text-xs text-slate-500 underline hover:text-slate-700"
                  >
                    Sign out
                  </button>
                </div>
              )}
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleClickAddEntry}
                className="rounded-lg border border-sky-500 bg-sky-50 px-4 py-2 text-sm font-medium text-sky-700 hover:bg-sky-100"
                title="Add Manual Pipeline entry (sign in if needed)"
              >
                Add Entry
              </button>
            </div>
          </div>
          {manualError ? (
            <div className="mx-4 mb-4 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900">
              <div>{manualError}</div>
              <div className="mt-1 text-xs text-amber-800">
                Ensure the sheet has a tab named &quot;Manual Pipeline&quot; with this exact header row: Customer Name, ARR Estimated, Quarter, Renewal Date, Stage, Product Class, Service Type, Notes, Account Owner, Created, Created By. (Quarter is auto-filled from Renewal Date when you add or update entries.)
              </div>
            </div>
          ) : null}
          <div className="w-full min-h-0 overflow-x-auto px-4 pb-4">
            <table className="w-full table-fixed divide-y divide-slate-200 text-sm [&_th]:px-2 [&_th]:py-2 [&_td]:px-2 [&_td]:py-2">
              <colgroup>
                <col style={{ width: 220 }} />
                <col style={{ width: 150 }} />
                <col style={{ width: 120 }} />
                <col style={{ width: 100 }} />
                <col style={{ width: 130 }} />
                <col style={{ width: 150 }} />
                <col style={{ width: 150 }} />
                <col style={{ width: 130 }} />
                <col />
                <col style={{ width: 120 }} />
                <col style={{ width: 180 }} />
                <col style={{ width: 76 }} />
              </colgroup>
              <thead className="bg-slate-50">
                <tr>
                  <Th className="w-[220px]">Customer</Th>
                  <Th className="w-[150px]">Owner</Th>
                  <Th align="right" className="w-[120px]">
                    ARR Est.
                  </Th>
                  <Th className="w-[100px]">Quarter</Th>
                  <Th className="w-[130px]">Renewal Date</Th>
                  <Th className="w-[150px]">Stage</Th>
                  <Th className="w-[150px]">Product / Class</Th>
                  <Th className="w-[130px]">Service Type</Th>
                  <Th className="min-w-0 w-auto">Notes</Th>
                  <Th className="w-[120px]">Created</Th>
                  <Th className="w-[180px]">Created By</Th>
                  <Th className="w-[76px] text-center">Actions</Th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {filteredManualEntries.length === 0 ? (
                  <tr>
                    <td
                      colSpan={12}
                      className="px-4 py-8 text-center text-sm text-slate-500"
                    >
                      {manualLoading
                        ? 'Loading…'
                        : manualError
                          ? 'Could not load Manual Pipeline entries.'
                          : 'No Manual Pipeline entries yet. Click Add Entry to add one.'}
                    </td>
                  </tr>
                ) : (
                  filteredManualEntries.map((entry) => (
                    <tr key={entry.id} className="hover:bg-slate-50/80 transition-colors">
                      <Td>
                        <span className="font-medium text-slate-900">
                          {entry.customerName}
                        </span>
                      </Td>
                      <Td>
                        <span className="text-xs text-slate-700">
                          {entry.accountOwner || '—'}
                        </span>
                      </Td>
                      <Td align="right">
                        <span className="tabular-nums">
                          {formatCurrency(entry.arrEstimated || 0)}
                        </span>
                      </Td>
                      <Td>
                        <span className="tabular-nums text-slate-700">
                          {getQuarterFromDate(entry.renewalDate) || '—'}
                        </span>
                      </Td>
                      <Td>
                        <span className="tabular-nums text-slate-700">
                          {entry.renewalDate || '—'}
                        </span>
                      </Td>
                      <Td>
                        <span
                          className={`inline-flex items-center gap-1 rounded-full border px-2.5 py-1 text-xs font-medium ${
                            statusStyles[entry.stage] || 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          <span
                            className={`h-1.5 w-1.5 rounded-full ${
                              statusDotStyles[entry.stage] || 'bg-slate-400'
                            }`}
                          />
                          {entry.stage || '—'}
                        </span>
                      </Td>
                      <Td>
                        <span className="text-xs text-slate-700">
                          {entry.productClass || '—'}
                        </span>
                      </Td>
                      <Td>
                        <span className="text-xs text-slate-700">
                          {entry.serviceType || '—'}
                        </span>
                      </Td>
                      <Td className="min-w-0 align-top">
                        <span className="block whitespace-normal break-words text-xs text-slate-600">
                          {entry.notes || '—'}
                        </span>
                      </Td>
                      <Td>
                        <span className="text-[11px] text-slate-500">
                          {entry.created ? new Date(entry.created).toLocaleDateString() : '—'}
                        </span>
                      </Td>
                      <Td className="min-w-0 align-top">
                        <span className="block truncate text-[11px] text-slate-600" title={entry.createdBy || ''}>
                          {entry.createdBy || '—'}
                        </span>
                      </Td>
                      <Td className="align-middle">
                        <div className="flex items-center justify-center gap-0.5">
                          <button
                            type="button"
                            onClick={() => handleManualEditClick(entry)}
                            className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
                            title="Edit entry"
                            aria-label="Edit Manual Pipeline entry"
                          >
                            <svg className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" aria-hidden>
                              <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" />
                              <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z" />
                            </svg>
                          </button>
                          <button
                            type="button"
                            onClick={() => handleManualDeleteClick(entry)}
                            className="rounded p-1.5 text-slate-500 hover:bg-rose-50 hover:text-rose-700"
                            title="Delete entry"
                            aria-label="Delete Manual Pipeline entry"
                          >
                            <svg className="h-4 w-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" aria-hidden>
                              <path d="M3 6h18M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2m3 0v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6h14zM10 11v6M14 11v6" />
                            </svg>
                          </button>
                        </div>
                      </Td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </section>

        {addModalOpen ? (
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
            onClick={() => {
              if (!addSubmitting) {
                setAddModalOpen(false);
                setAddFormFieldErrors({});
                setEditingManualSheetRow(null);
                setManualEditPreserve({ created: '', createdBy: '' });
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Escape' && !addSubmitting) {
                setAddModalOpen(false);
                setAddFormFieldErrors({});
                setEditingManualSheetRow(null);
                setManualEditPreserve({ created: '', createdBy: '' });
              }
            }}
            role="dialog"
            aria-modal="true"
            aria-labelledby="add-entry-title"
          >
            <div
              className="max-h-[90vh] w-full max-w-lg overflow-y-auto rounded-xl border border-slate-200 bg-white p-6 shadow-xl"
              onClick={(e) => e.stopPropagation()}
            >
              <h2 id="add-entry-title" className="text-lg font-semibold text-slate-900">
                {editingManualSheetRow != null
                  ? 'Edit Manual Pipeline entry'
                  : 'Add Manual Pipeline entry'}
              </h2>
              <form onSubmit={handleAddEntry} className="mt-4 space-y-4" noValidate>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Customer Name
                  </label>
                  <input
                    type="text"
                    value={addForm.customerName}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, customerName: e.target.value }));
                      clearAddFormFieldError('customerName');
                    }}
                    className={`mt-1 w-full rounded-lg border px-3 py-2 text-sm ${addFieldBorderClass('customerName')}`}
                  />
                  {addFormFieldErrors.customerName ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.customerName}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    ARR Estimated
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="1"
                    value={addForm.arrEstimated}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, arrEstimated: e.target.value }));
                      clearAddFormFieldError('arrEstimated');
                    }}
                    className={`mt-1 w-full rounded-lg border px-3 py-2 text-sm ${addFieldBorderClass('arrEstimated')}`}
                  />
                  {addFormFieldErrors.arrEstimated ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.arrEstimated}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Renewal / Expected Close Date
                  </label>
                  <input
                    type="date"
                    value={addForm.renewalDate}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, renewalDate: e.target.value }));
                      clearAddFormFieldError('renewalDate');
                    }}
                    className={`mt-1 w-full rounded-lg border px-3 py-2 text-sm ${addFieldBorderClass('renewalDate')}`}
                  />
                  {addFormFieldErrors.renewalDate ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.renewalDate}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Stage / Status
                  </label>
                  <select
                    value={addForm.stage}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, stage: e.target.value }));
                      clearAddFormFieldError('stage');
                    }}
                    className={`mt-1 w-full rounded-lg border bg-white px-3 py-2 text-sm ${addFieldBorderClass('stage')}`}
                  >
                    {[
                      { value: 'Confirmed', label: 'Closed Won' },
                      { value: 'In Negotiation', label: 'In Negotiation' },
                      { value: 'Qualified', label: 'Qualified' },
                      { value: 'Unqualified', label: 'Unqualified' },
                      { value: 'Cancelled', label: 'Cancelled' },
                    ].map(({ value, label }) => (
                      <option key={value} value={value}>{label}</option>
                    ))}
                  </select>
                  {addFormFieldErrors.stage ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.stage}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Product / Class
                  </label>
                  <input
                    type="text"
                    value={addForm.productClass}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, productClass: e.target.value }));
                      clearAddFormFieldError('productClass');
                    }}
                    className={`mt-1 w-full rounded-lg border px-3 py-2 text-sm ${addFieldBorderClass('productClass')}`}
                  />
                  {addFormFieldErrors.productClass ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.productClass}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Service Type
                  </label>
                  <input
                    type="text"
                    value={addForm.serviceType}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, serviceType: e.target.value }));
                      clearAddFormFieldError('serviceType');
                    }}
                    className={`mt-1 w-full rounded-lg border px-3 py-2 text-sm ${addFieldBorderClass('serviceType')}`}
                  />
                  {addFormFieldErrors.serviceType ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.serviceType}</p>
                  ) : null}
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Notes / Next Steps
                  </label>
                  <textarea
                    rows={3}
                    value={addForm.notes}
                    onChange={(e) => setAddForm((f) => ({ ...f, notes: e.target.value }))}
                    className="mt-1 w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600">
                    Account Owner
                  </label>
                  <select
                    value={addForm.accountOwner}
                    onChange={(e) => {
                      setAddForm((f) => ({ ...f, accountOwner: e.target.value }));
                      clearAddFormFieldError('accountOwner');
                    }}
                    className={`mt-1 w-full rounded-lg border bg-white px-3 py-2 text-sm ${addFieldBorderClass('accountOwner')}`}
                  >
                    <option value="">Select owner…</option>
                    {manualFormOwnerOptions.map((name) => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                  {addFormFieldErrors.accountOwner ? (
                    <p className="mt-0.5 text-xs text-rose-600">{addFormFieldErrors.accountOwner}</p>
                  ) : null}
                  <p className="mt-0.5 text-[11px] text-slate-500">
                    Same owners as the portfolio filter (Account Owner column for {yearFilter})
                  </p>
                </div>
                <input
                  type="hidden"
                  name="createdBy"
                  value={(googleUser?.email || googleUser?.name || '').trim()}
                  tabIndex={-1}
                  aria-hidden="true"
                  onChange={() => {}}
                />
                <div className="flex gap-2 pt-2">
                  <button
                    type="submit"
                    disabled={addSubmitting}
                    className="rounded-lg bg-sky-600 px-4 py-2 text-sm font-medium text-white hover:bg-sky-700 disabled:opacity-50"
                  >
                    {addSubmitting
                      ? 'Saving…'
                      : editingManualSheetRow != null
                        ? 'Update entry'
                        : 'Save entry'}
                  </button>
                  <button
                    type="button"
                    disabled={addSubmitting}
                    onClick={() => {
                      setAddModalOpen(false);
                      setAddFormFieldErrors({});
                      setEditingManualSheetRow(null);
                      setManualEditPreserve({ created: '', createdBy: '' });
                    }}
                    className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50"
                  >
                    Cancel
                  </button>
                </div>
              </form>
            </div>
          </div>
        ) : null}
      </div>
    </div>
  );
}

function SummaryCard({ label, value, trend, tone = 'default' }) {
  const toneClasses =
    tone === 'warning'
      ? 'border-amber-100 bg-amber-50'
      : tone === 'danger'
      ? 'border-rose-100 bg-rose-50'
      : 'border-slate-100 bg-white';

  return (
    <div
      className={`min-w-0 rounded-xl border ${toneClasses} px-4 py-4 shadow-sm flex flex-col justify-between`}
    >
      <div>
        <p className="text-xs font-medium uppercase tracking-wide text-slate-500">
          {label}
        </p>
        <p className="mt-2 text-xl font-semibold text-slate-900">{value}</p>
      </div>
      <p className="mt-3 text-xs text-slate-500">{trend}</p>
    </div>
  );
}

function SortableTh({
  sortField,
  currentField,
  direction,
  onSort,
  align = 'left',
  className = '',
  children,
}) {
  const active = currentField === sortField;
  const alignCls =
    align === 'right' ? 'text-right' : align === 'center' ? 'text-center' : 'text-left';
  const justifyCls =
    align === 'right' ? 'justify-end' : align === 'center' ? 'justify-center' : 'justify-start';
  return (
    <th
      scope="col"
      className={`px-4 py-3 text-xs font-semibold uppercase tracking-wide text-slate-500 whitespace-nowrap ${alignCls} ${className}`}
    >
      <button
        type="button"
        onClick={() => onSort(sortField)}
        className={`inline-flex w-full items-center gap-1 rounded px-0.5 py-0.5 font-semibold uppercase tracking-wide transition hover:bg-slate-100 hover:text-slate-700 focus:outline-none focus:ring-1 focus:ring-sky-500 ${justifyCls}`}
      >
        <span>{children}</span>
        <span
          className="text-[10px] font-normal leading-none text-slate-400 tabular-nums select-none"
          aria-hidden
        >
          {active ? (direction === 'asc' ? '▲' : '▼') : '⇅'}
        </span>
      </button>
    </th>
  );
}

function Th({ children, align = 'left', className = '' }) {
  const alignCls =
    align === 'right' ? 'text-right' : align === 'center' ? 'text-center' : 'text-left';
  return (
    <th
      scope="col"
      className={`px-4 py-3 text-xs font-semibold uppercase tracking-wide text-slate-500 whitespace-nowrap ${alignCls} ${className}`}
    >
      {children}
    </th>
  );
}

function Td({ children, align = 'left', className = '' }) {
  return (
    <td
      className={`px-4 py-3 align-top text-sm text-slate-800 ${
        align === 'right' ? 'text-right' : 'text-left'
      } ${className}`}
    >
      {children}
    </td>
  );
}

function FilterSelect({ label, value, onChange, options, allLabel }) {
  return (
    <label className="flex items-center gap-1.5 text-xs text-slate-600">
      <span className="whitespace-nowrap text-[11px] font-medium uppercase tracking-wide text-slate-500">
        {label}
      </span>
      <select
        className="min-w-[9rem] rounded-full border border-slate-200 bg-white px-3 py-1 text-xs text-slate-800 shadow-sm hover:border-slate-300 focus:border-sky-500 focus:outline-none focus:ring-1 focus:ring-sky-500"
        value={value}
        onChange={(e) => onChange(e.target.value)}
      >
        {options.map((opt) => (
          <option key={opt} value={opt}>
            {opt === 'All' ? allLabel : opt}
          </option>
        ))}
      </select>
    </label>
  );
}

export default App;
