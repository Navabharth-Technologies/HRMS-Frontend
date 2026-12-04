import { ParticleBackground } from './ParticleBackground';
import { DEFAULT_STANDALONE_EMPLOYEES, DEFAULT_STANDALONE_DASHBOARD, DEFAULT_STANDALONE_ADMINS } from './mockData';
import * as XLSX from 'xlsx';
import React, { useState, useEffect, useRef } from 'react';
import {
  Users,
  Clock,
  Coffee,
  Calendar,
  FileText,
  DollarSign,
  ShieldCheck,
  Cpu,
  RefreshCw,
  Download,
  Plus,
  Trash2,
  CheckCircle,
  AlertTriangle,
  LogOut,
  ChevronRight,
  TrendingUp,
  Percent,
  Search,
  Check,
  Edit2,
  UserCheck,
  Briefcase,
  Layers,
  Building2,
  BadgeDollarSign,
  Receipt,
  UserCog,
  CheckSquare,
  Landmark,
  FileSpreadsheet,
  Upload,
  LayoutDashboard,
  X
} from 'lucide-react';
import { generateMonthlyAttendancePDF, generateSalarySlipPDF } from './utils/pdfGenerator';

const API_BASE = import.meta.env.VITE_API_URL || 'http://localhost:5000/api';

const DEFAULT_PERMISSIONS = [
  { id: 'attendance_tracking', label: 'Attendance & Workforce Module', desc: 'Employees directory, daily punches, breaks, and monthly register' },
  { id: 'leave_cl_balance', label: 'CL & Leave Balance Module', desc: 'Casual leave quotas, leave usage, and excess LOP tracking' },
  { id: 'payroll_management', label: 'Payroll, Loans & Statutory Module', desc: 'Loans & advances, PF & ESI calculations, monthly deductions, and salary slips' },
  { id: 'reports_and_slips', label: 'PDF Reports & Slips Module', desc: 'Download attendance registers and salary slips' }
];

const normalizePermissions = (rawPerms = []) => {
  const mapped = [];
  (Array.isArray(rawPerms) ? rawPerms : []).forEach((p) => {
    if (p === 'attendance_tracking' || p === 'attendance_management' || p === 'breaks_lunch_tracking' || p === 'employee_management') {
      mapped.push('attendance_tracking');
    } else if (p === 'leave_cl_balance' || p === 'leave_management') {
      mapped.push('leave_cl_balance');
    } else if (p === 'payroll_management' || p === 'monthly_deductions_payroll' || p === 'pf_esi_calculating' || p === 'loans_advances') {
      mapped.push('payroll_management');
    } else if (p === 'reports_and_slips' || p === 'reports_management') {
      mapped.push('reports_and_slips');
    }
  });
  return Array.from(new Set(mapped));
};

export default function App() {
  const [token, setToken] = useState(localStorage.getItem('hrms_token') || '');
  const [customPermissions, setCustomPermissions] = useState(() => {
    const saved = localStorage.getItem('hrms_custom_perms');
    return DEFAULT_PERMISSIONS;
  });
  const [newPermissionField, setNewPermissionField] = useState({ label: '', desc: '' });
  const [showAddPermInput, setShowAddPermInput] = useState(false);
  const [user, setUser] = useState(() => {
    const saved = localStorage.getItem('hrms_user');
    return saved ? JSON.parse(saved) : null;
  });

  // Login Form State
  const [loginUsername, setLoginUsername] = useState('superadmin');
  const [loginPassword, setLoginPassword] = useState('superadmin123');
  const [loginError, setLoginError] = useState('');
  const [isLoggingIn, setIsLoggingIn] = useState(false);

  // Active Navigation Tab
  const [activeTab, setActiveTab] = useState('overview');
  const mainScrollRef = useRef(null);

  useEffect(() => {
    if (mainScrollRef.current) {
      mainScrollRef.current.scrollTop = 0;
    }
  }, [activeTab]);

  // Executive Dashboard Overview State
  const [dashboardOverview, setDashboardOverview] = useState(null);
  const [loadingOverview, setLoadingOverview] = useState(false);
  const [overviewDrilldownModal, setOverviewDrilldownModal] = useState(null); // 'total_employees' | 'present_today' | null
  const [showFullDayAttendance, setShowFullDayAttendance] = useState(false); // toggle inline full current day attendance table

  // Shared Data States
  const [employees, setEmployees] = useState([]);
  const [selectedEmp, setSelectedEmp] = useState('');
  const [selectedMonth, setSelectedMonth] = useState('2026-10');
  const [searchEmployeeQuery, setSearchEmployeeQuery] = useState('');
  const [profileModalEmp, setProfileModalEmp] = useState(null); // Active employee for 360-degree profile modal
  const [profileModalTab, setProfileModalTab] = useState('overview'); // 'overview', 'loans_cl', 'pf_esi', 'bank'

  // New Employee Onboarding Modal State
  const [showOnboardingModal, setShowOnboardingModal] = useState(false);
  const [onboardingTab, setOnboardingTab] = useState('basic'); // 'basic', 'personal', 'statutory', 'bank'
  const [onboardingData, setOnboardingData] = useState({
    emp_code: '',
    name: '',
    department: 'Offset Press & Production',
    designation: '',
    date_of_joining: '',
    base_salary: '',
    phone: '',
    email: '',
    cl_balance: '',
    dob: '',
    gender: '',
    blood_group: '',
    emergency_phone: '',
    emergency_relation: '',
    emergency_contact: '',
    address: '',
    pan_number: '',
    aadhaar_number: '',
    pf_number: '',
    uan_number: '',
    esi_number: '',
    bank_name: '',
    account_number: '',
    ifsc_code: '',
    branch_name: ''
  });
  const [onboardingLoading, setOnboardingLoading] = useState(false);
  const [onboardingErrors, setOnboardingErrors] = useState({});

  const hasConsecutiveAlphaRepeat = (val) => /([a-zA-Z])\1{3,}/i.test(String(val || ''));
  const hasConsecutiveDigitRepeat = (val) => /(\d)\1{3,}/.test(String(val || ''));
  const hasConsecutiveAlnumRepeat = (val) => /([a-zA-Z0-9])\1{3,}/i.test(String(val || ''));
  const hasMinThreeEmailAlpha = (email) => ((String(email || '').split('@')[0] || '').match(/[A-Za-z]/g) || []).length >= 3;

  const sanitizeAlphabetName = (val) =>
    String(val || '')
      .replace(/[^a-zA-Z\s]/g, '')
      .replace(/^\s+/, '')
      .replace(/([a-zA-Z])\1{3,}/gi, '$1$1$1');

  const sanitizePhoneDigits = (val) =>
    String(val || '')
      .replace(/[^0-9]/g, '')
      .replace(/^[0-5]+/, '')
      .replace(/(\d)\1{3,}/g, '$1$1$1')
      .slice(0, 10);

  const sanitizeAlnumNoSpecial = (val) =>
    String(val || '')
      .replace(/[^a-zA-Z0-9\s]/g, '')
      .replace(/^\s+/, '');

  const to24HourTime = (timeStr) => {
    const clean = String(timeStr || '').trim();
    if (!clean || clean === '-') return '';
    const ampmMatch = clean.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)$/i);
    if (ampmMatch) {
      let hrs = parseInt(ampmMatch[1], 10);
      const mins = ampmMatch[2];
      const secs = ampmMatch[3] || '00';
      const period = ampmMatch[4].toUpperCase();
      if (period === 'PM' && hrs < 12) hrs += 12;
      if (period === 'AM' && hrs === 12) hrs = 0;
      return `${String(hrs).padStart(2, '0')}:${mins}:${secs}`;
    }
    const match24 = clean.match(/^(\d{2}):(\d{2})(?::(\d{2}))?$/);
    return match24 ? `${match24[1]}:${match24[2]}:${match24[3] || '00'}` : '';
  };

  const to12HourAmPm = (time24) => {
    const clean = String(time24 || '').trim();
    if (!clean) return '';
    const match = clean.match(/^(\d{2}):(\d{2})(?::(\d{2}))?$/);
    if (!match) return clean;
    let hrs = parseInt(match[1], 10);
    const mins = match[2];
    const secs = match[3] || '00';
    const period = hrs >= 12 ? 'PM' : 'AM';
    hrs = hrs % 12 || 12;
    return `${String(hrs).padStart(2, '0')}:${mins}:${secs} ${period}`;
  };

  const sanitizeOfficialEmail = (raw) => {
    const clean = String(raw || '').replace(/\s+/g, '');
    const parts = clean.split('@');
    const cleanPrefix = (parts[0] || '')
      .replace(/[^a-zA-Z0-9]/g, '')
      .replace(/([a-zA-Z0-9])\1{3,}/gi, '$1$1$1');
    if (parts.length <= 1) return cleanPrefix;
    const rawDomain = parts.slice(1).join('').replace(/[^a-zA-Z.]/g, '');
    const comMatch = rawDomain.match(/^(.*?\.com)/i);
    const cleanDomain = comMatch ? comMatch[1].toLowerCase() : rawDomain.toLowerCase();
    return `${cleanPrefix}@${cleanDomain}`;
  };

  const sanitizePAN = (val) => {
    let res = '';
    for (const ch of String(val || '').toUpperCase().replace(/[^A-Z0-9]/g, '')) {
      const idx = res.length;
      if (idx < 5) {
        if (/[A-Z]/.test(ch)) res += ch;
      } else if (idx < 9) {
        if (/[0-9]/.test(ch)) res += ch;
      } else if (idx === 9) {
        if (/[A-Z]/.test(ch)) res += ch;
      }
      if (res.length >= 10) break;
    }
    return res;
  };

  const sanitizePFNumber = (val) => {
    const upper = String(val || '').toUpperCase();
    const hasTrailingSlash = upper.endsWith('/');
    let raw = '';
    for (const ch of upper.replace(/[^A-Z0-9]/g, '')) {
      const idx = raw.length;
      if (idx < 5) {
        if (/[A-Z]/.test(ch)) raw += ch;
      } else if (idx < 22) {
        if (/[0-9]/.test(ch)) raw += ch;
      }
    }
    const parts = [
      raw.slice(0, 2),
      raw.slice(2, 5),
      raw.slice(5, 12),
      raw.slice(12, 15),
      raw.slice(15, 22)
    ].filter((p) => p.length > 0);
    let formatted = parts.join('/');
    if (hasTrailingSlash && (raw.length === 2 || raw.length === 5 || raw.length === 12 || raw.length === 15)) {
      formatted += '/';
    }
    return formatted;
  };

  const sanitizeIFSC = (val) => {
    let res = '';
    for (const ch of String(val || '').toUpperCase().replace(/[^A-Z0-9]/g, '')) {
      const idx = res.length;
      if (idx < 4) {
        if (/[A-Z]/.test(ch)) res += ch;
      } else if (idx === 4) {
        if (ch === '0') res += ch;
      } else if (idx < 11) {
        res += ch;
      }
      if (res.length >= 11) break;
    }
    return res;
  };

  const validateAlphabetField = (val, label) => {
    const trimmed = String(val || '').trim();
    if (!trimmed) return '';
    if (!/^[A-Za-z]+(?:\s+[A-Za-z]+)*$/.test(trimmed)) {
      return `${label} must contain alphabets only`;
    }
    if (hasConsecutiveAlphaRepeat(trimmed)) {
      return `${label} cannot repeat the same character more than 3 times continuously`;
    }
    return '';
  };

  const validatePhoneField = (val, label = 'Phone') => {
    if (!val) return '';
    if (!/^[6-9]\d{9}$/.test(val)) {
      return `${label} must be exact 10 digits starting with 6, 7, 8, or 9`;
    }
    if (hasConsecutiveDigitRepeat(val)) {
      return `${label} cannot repeat the same digit more than 3 times continuously`;
    }
    return '';
  };

  const validateOfficialEmailField = (val) => {
    if (!val) return '';
    const [prefix = ''] = String(val).split('@');
    if (!/^[A-Za-z0-9]+@gmail\.com$/.test(val) || !hasMinThreeEmailAlpha(val) || hasConsecutiveAlnumRepeat(prefix)) {
      return 'Mail ID must have an alphanumeric prefix (min 3 alphabets, max 3 continuous identical chars) and end with @gmail.com';
    }
    return '';
  };

  const validateOnboardingTab = (tabName, data) => {
    const errs = {};
    if (tabName === 'basic' || tabName === 'all') {
      if (!data.emp_code?.trim()) errs.emp_code = 'Employee Code is required';
      if (!data.name?.trim()) errs.name = 'Full Name is required';
      else {
        const nameErr = validateAlphabetField(data.name, 'Name');
        if (nameErr) errs.name = nameErr;
      }
      if (data.designation && !/^[A-Za-z0-9\s]+$/.test(data.designation.trim())) {
        errs.designation = 'Job Role must contain alphanumeric characters only';
      }
      if (!data.base_salary || !/^\d{1,6}$/.test(String(data.base_salary)) || Number(data.base_salary) <= 0) {
        errs.base_salary = 'Base Salary must be 1 to 6 digits only';
      }
    }

    if (tabName === 'personal' || tabName === 'all') {
      const phoneErr = validatePhoneField(data.phone, 'Phone');
      if (phoneErr) errs.phone = phoneErr;
      const emailErr = validateOfficialEmailField(data.email);
      if (emailErr) errs.email = emailErr;
      if (data.blood_group && !/^[A-Za-z]{1,2}[+-]$/.test(data.blood_group)) {
        errs.blood_group = 'Blood group must be max 2 alphabets followed by + or - (e.g. A+, AB-)';
      }
      const emergPhoneErr = validatePhoneField(data.emergency_phone, 'Emergency number');
      if (emergPhoneErr) errs.emergency_phone = emergPhoneErr;
      const emergRelErr = validateAlphabetField(data.emergency_relation, 'Relation');
      if (emergRelErr) errs.emergency_relation = emergRelErr;
      if (data.address && !/^[A-Za-z0-9\s]+$/.test(data.address.trim())) {
        errs.address = 'Address must contain alphanumeric characters only (no special characters)';
      }
    }

    if (tabName === 'statutory' || tabName === 'all') {
      if (data.pan_number && !/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(data.pan_number)) {
        errs.pan_number = 'PAN must be 10 chars: 5 uppercase letters, 4 digits, 1 uppercase letter (e.g. ABCDE1234F)';
      }
      if (data.aadhaar_number && !/^\d{12}$/.test(data.aadhaar_number)) {
        errs.aadhaar_number = 'Aadhaar must be exact 12 digits';
      }
      if (data.pf_number && !/^[A-Z]{2}\/[A-Z]{3}\/\d{7}\/\d{3}\/\d{7}$/.test(data.pf_number)) {
        errs.pf_number = 'PF format: XX/XXX/0000000/000/0000000 (e.g. MH/BAN/0000064/000/0000123)';
      }
      if (data.uan_number && !/^\d{12}$/.test(data.uan_number)) {
        errs.uan_number = 'UAN must be exact 12 digits';
      }
      if (data.esi_number && !/^\d{10}$/.test(data.esi_number)) {
        errs.esi_number = 'ESIC Insurance Number must be exact 10 digits';
      }
      if (data.cl_balance !== '' && data.cl_balance !== undefined && !/^\d{2}$/.test(String(data.cl_balance))) {
        errs.cl_balance = 'Annual CL Balance must be exact 2 digits (e.g. 12 or 08)';
      }
    }

    if (tabName === 'bank' || tabName === 'all') {
      const bankErr = validateAlphabetField(data.bank_name, 'Bank Name');
      if (bankErr) errs.bank_name = bankErr;
      if (data.account_number && !/^\d{9,18}$/.test(data.account_number)) {
        errs.account_number = 'Account Number must be 9 to 18 digits only';
      }
      if (data.ifsc_code && !/^[A-Z]{4}0[A-Z0-9]{6}$/.test(data.ifsc_code)) {
        errs.ifsc_code = 'IFSC must be 11 chars: 4 uppercase letters, 0 as 5th char, 6 alphanumeric (e.g. ABCD0123456)';
      }
      const branchErr = validateAlphabetField(data.branch_name, 'Branch Location');
      if (branchErr) errs.branch_name = branchErr;
    }

    return errs;
  };

  const validateEditEmployee = (data) => {
    const errs = {};
    if (!data.name?.trim()) errs.name = 'Full Name is required';
    else {
      const nameErr = validateAlphabetField(data.name, 'Name');
      if (nameErr) errs.name = nameErr;
    }
    if (data.designation && !/^[A-Za-z0-9\s]+$/.test(String(data.designation).trim())) {
      errs.designation = 'Job Role must contain alphanumeric characters only';
    }
    if (!data.base_salary || !/^\d{1,6}$/.test(String(data.base_salary)) || Number(data.base_salary) <= 0) {
      errs.base_salary = 'Base Salary must be 1 to 6 digits only';
    }
    const phoneErr = validatePhoneField(String(data.phone || ''), 'Phone');
    if (phoneErr) errs.phone = phoneErr;
    const emailErr = validateOfficialEmailField(String(data.email || '').trim());
    if (emailErr) errs.email = emailErr;
    if (data.cl_balance !== '' && data.cl_balance !== undefined && data.cl_balance !== null && !/^\d{2}$/.test(String(data.cl_balance))) {
      errs.cl_balance = 'CL Balance must be exact 2 digits (e.g. 12 or 08)';
    }
    if (data.pan_number && !/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(String(data.pan_number))) {
      errs.pan_number = 'PAN must follow ABCDE1234F format';
    }
    if (data.account_number && !/^\d{9,18}$/.test(String(data.account_number))) {
      errs.account_number = 'Account Number must be 9 to 18 digits only';
    }
    return errs;
  };

  // Edit Employee State
  const [editingEmp, setEditingEmp] = useState(null);
  const [editFormData, setEditFormData] = useState({});
  const [editEmpErrors, setEditEmpErrors] = useState({});
  const [isUpdatingEmp, setIsUpdatingEmp] = useState(false);

  // Attendance Data
  const [attendanceData, setAttendanceData] = useState(null);
  const [loadingAttendance, setLoadingAttendance] = useState(false);

  // Sub Admins (Super Admin only)
  const [adminsList, setAdminsList] = useState([]);
  const [newAdmin, setNewAdmin] = useState({ username: '', password: '', name: '', permissions: [] });
  const [newAdminErrors, setNewAdminErrors] = useState({});
  const [editingAdmin, setEditingAdmin] = useState(null);
  const [editAdminForm, setEditAdminForm] = useState({ name: '', username: '', password: '', permissions: [] });
  const [editAdminErrors, setEditAdminErrors] = useState({});
  const [isUpdatingAdmin, setIsUpdatingAdmin] = useState(false);

  // Custom Standard Confirmation Dialog Modal State (Replaces native browser popup)
  const [confirmDialog, setConfirmDialog] = useState(null);
  const [editingClEmp, setEditingClEmp] = useState(null); // { emp_code, name, cl_balance }
  const [editingPayrollModal, setEditingPayrollModal] = useState(null); // { pfDeduction, esiDeduction, loanAdvanceDeduction, otherDeductions, otAmount, lessDutyDeduction }
  const [newClVal, setNewClVal] = useState('');
  const [isUpdatingCl, setIsUpdatingCl] = useState(false);
  // shape: { title: '', message: '', confirmLabel: '', confirmStyle: 'danger'|'primary', onConfirm: () => void }

  // Custom Alert Toast / Modal State
  const triggerAlert = (title, message) => {
    setConfirmDialog({
      title,
      message,
      confirmLabel: 'OK',
      confirmStyle: 'primary',
      isAlert: true,
      onConfirm: () => setConfirmDialog(null)
    });
  };

  // Biometric Terminal Sync State
  const [biometricDevices, setBiometricDevices] = useState([]);
  const [isSyncingBiometric, setIsSyncingBiometric] = useState(false);
  const [syncStatusMsg, setSyncStatusMsg] = useState('');
  const [rawPunches, setRawPunches] = useState([]);

  // Loans State
  const [loansList, setLoansList] = useState([]);
  const [newLoan, setNewLoan] = useState({ emp_code: 'EMP101', loan_type: 'Salary Advance', total_amount: 5000, monthly_deduction: 1000, tenure_months: 5, start_month: '2026-10' });

  // Company Holidays & Calendar State
  const [holidaysList, setHolidaysList] = useState([]);
  const [holidayModal, setHolidayModal] = useState(false);
  const [newHoliday, setNewHoliday] = useState({ date: '2026-10-15', title: '', type: 'Company Holiday', description: '' });
  const [holidayErrors, setHolidayErrors] = useState({});
  const [calendarViewMode, setCalendarViewMode] = useState('table'); // 'table' or 'calendar'
  const [attendanceAdjustmentModal, setAttendanceAdjustmentModal] = useState(null); // record to adjust manually
  const [attendanceRemarksError, setAttendanceRemarksError] = useState('');

  // Monthly Payroll Calculation Preview State
  const [payrollPreview, setPayrollPreview] = useState(null);
  const [payrollLoading, setPayrollLoading] = useState(false);
  const [payrollSuccessMsg, setPayrollSuccessMsg] = useState('');
  const [payrollHistory, setPayrollHistory] = useState([]);

  // Global Notification
  const [notification, setNotification] = useState('');

  const triggerNotify = (msg) => {
    setNotification(msg);
    setTimeout(() => setNotification(''), 4000);
  };

  // Check if current user has permission (with backwards compatibility aliases)
  const hasPerm = (permKey) => {
    if (!user) return false;
    if (user.role === 'super_admin') return true;
    const perms = user.permissions || [];
    if (perms.includes(permKey)) return true;

    // Attendance & breaks compatibility
    if (permKey === 'attendance_tracking' && (perms.includes('attendance_management') || perms.includes('breaks_lunch_tracking'))) return true;
    if (permKey === 'breaks_lunch_tracking' && (perms.includes('attendance_management') || perms.includes('attendance_tracking'))) return true;
    if (permKey === 'attendance_management' && (perms.includes('attendance_tracking') || perms.includes('breaks_lunch_tracking'))) return true;

    // Leave & CL compatibility
    if (permKey === 'leave_cl_balance' && perms.includes('leave_management')) return true;
    if (permKey === 'leave_management' && perms.includes('leave_cl_balance')) return true;

    // Payroll, PF/ESI & Monthly Deductions compatibility
    if (permKey === 'pf_esi_calculating' && perms.includes('payroll_management')) return true;
    if (permKey === 'monthly_deductions_payroll' && perms.includes('payroll_management')) return true;
    if (permKey === 'payroll_management' && (perms.includes('monthly_deductions_payroll') || perms.includes('pf_esi_calculating') || perms.includes('loans_advances'))) return true;

    // Loans compatibility
    if (permKey === 'loans_advances' && perms.includes('payroll_management')) return true;

    // Biometric & Reports compatibility
    if (permKey === 'biometric_device_manager' && perms.includes('biometric_sync')) return true;
    if (permKey === 'reports_and_slips' && perms.includes('reports_management')) return true;

    return false;
  };

  const hasAnyPerm = (permKeys = []) => {
    if (!user) return false;
    if (user.role === 'super_admin') return true;
    return permKeys.some(key => hasPerm(key));
  };

  // Login Handler
  const handleLogin = async (e) => {
    e.preventDefault();
    setLoginError('');
    setIsLoggingIn(true);
    try {
      const res = await fetch(`${API_BASE}/auth/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: loginUsername, password: loginPassword })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Login failed');

      localStorage.setItem('hrms_token', data.token);
      localStorage.setItem('hrms_user', JSON.stringify(data.user));
      setToken(data.token);
      setUser(data.user);

      // Strict role-based landing tab redirection
      if (data.user.role === 'super_admin') {
        setActiveTab('overview');
      } else {
        const p = normalizePermissions(data.user.permissions || []);
        if (p.includes('reports_and_slips')) {
          setActiveTab('reports');
        } else if (p.includes('leave_cl_balance') && !p.includes('attendance_tracking')) {
          setActiveTab('leaves');
        } else if (p.includes('payroll_management')) {
          setActiveTab('payroll');
        } else if (p.includes('attendance_tracking')) {
          setActiveTab('attendance');
        } else {
          setActiveTab('employees');
        }
      }
      triggerNotify(`Welcome back, ${data.user.name}!`);
    } catch (err) {
      setLoginError(err.message || 'Failed to connect to backend server');
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogout = () => {
    localStorage.removeItem('hrms_token');
    localStorage.removeItem('hrms_user');
    setToken('');
    setUser(null);
  };

  // Fetch live employee list from MS SQL Server backend
  const fetchEmployees = async () => {
    if (!token) return [];
    try {
      const res = await fetch(`${API_BASE}/employees`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.status === 401 || res.status === 403) {
        handleLogout();
        return [];
      }
      if (res.ok) {
        const data = await res.json();
        const list = Array.isArray(data) ? data : [];
        setEmployees(list);
        return list;
      }
    } catch (e) {
      console.error('Failed to fetch employees from backend:', e);
    }
    return null;
  };

  // Fetch Executive Dashboard Overview from MS SQL Server backend
  const fetchDashboardOverview = async () => {
    if (!token) return null;
    setLoadingOverview(true);
    try {
      const res = await fetch(`${API_BASE}/dashboard/overview`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.status === 401 || res.status === 403) {
        handleLogout();
        return null;
      }
      if (res.ok) {
        const data = await res.json();
        if (data && data.stats) {
          setDashboardOverview(data);
          return data;
        }
      }
    } catch (e) {
      console.error('Failed to fetch dashboard overview from backend:', e);
    } finally {
      setLoadingOverview(false);
    }
    return null;
  };

  // Fetch Monthly Attendance for chosen employee & month
  const fetchAttendance = async () => {
    if (!token || !selectedEmp) {
      setAttendanceData(null);
      return;
    }
    setLoadingAttendance(true);
    try {
      const res = await fetch(`${API_BASE}/attendance/monthly?emp_code=${selectedEmp}&month_year=${selectedMonth}`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) {
        const data = await res.json();
        setAttendanceData(data);
      }
    } catch (e) {
      console.error(e);
    } finally {
      setLoadingAttendance(false);
    }
  };

  // Fetch Sub Admins
  const fetchAdmins = async () => {
    if (!token) return;
    try {
      const res = await fetch(`${API_BASE}/admins`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) {
        const data = await res.json();
        if (Array.isArray(data)) {
          setAdminsList(data);
          return;
        }
      }
    } catch (e) {
      console.warn('Failed to fetch sub-admins:', e);
    }
  };

  // Fetch Biometric Devices & Raw Punches
  const fetchBiometricData = async () => {
    if (!token || !hasPerm('biometric_device_manager')) return;
    try {
      const devRes = await fetch(`${API_BASE}/biometric/devices`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (devRes.ok) {
        setBiometricDevices(await devRes.json());
      }
      const rawRes = await fetch(`${API_BASE}/biometric/raw-logs`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (rawRes.ok) {
        setRawPunches(await rawRes.json());
      }
    } catch (e) {
      console.error(e);
    }
  };

  // Trigger Automatic Machine Punch Sync
  const handleSyncBiometric = async () => {
    setIsSyncingBiometric(true);
    setSyncStatusMsg('Connecting to Biometric Hardware over TCP/IP 4370...');
    try {
      const res = await fetch(`${API_BASE}/biometric/sync`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify({ device_id: 'DEVICE_MAIN_01' })
      });
      const data = await res.json();
      if (res.ok) {
        setSyncStatusMsg('Sync Complete: Real-time logs fetched and ingested successfully!');
        triggerNotify('Biometric punches fetched automatically from terminal');
        fetchBiometricData();
        fetchAttendance();
      }
    } catch (e) {
      setSyncStatusMsg('Sync failed: Hardware connection timeout');
    } finally {
      setTimeout(() => {
        setIsSyncingBiometric(false);
      }, 1500);
    }
  };

  // Fetch Loans
  const fetchLoans = async () => {
    if (!token || !hasPerm('loans_advances')) return;
    try {
      const res = await fetch(`${API_BASE}/loans`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) setLoansList(await res.json());
    } catch (e) {
      console.error(e);
    }
  };

  // Clear / Repay Loan in full or recorded installments
  // Automatically updates status to 'Closed', remaining balance to 0, and halts salary deductions
  const handleClearLoan = async (loan) => {
    if (!hasPerm('loans_advances')) {
      triggerAlertModal('Unauthorized', 'You do not have permission to clear loans.');
      return;
    }
    setConfirmDialog({
      title: 'Clear Loan Balance',
      message: `Mark ${loan.loan_type} for ${loan.emp_name || loan.emp_code} (Balance: ₹${loan.remaining_balance?.toLocaleString('en-IN')}) as FULLY CLEARED? This will immediately halt monthly salary deductions.`,
      confirmLabel: 'Confirm & Clear Loan',
      confirmStyle: 'primary',
      onConfirm: async () => {
        try {
          const res = await fetch(`${API_BASE}/loans/${loan.id}/clear`, {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              Authorization: `Bearer ${token}`
            },
            body: JSON.stringify({ clear_full: true })
          });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || 'Failed to clear loan');
          triggerNotify(`Loan for ${loan.emp_code} cleared! Monthly salary deductions stopped.`);
          fetchLoans();
          fetchPayrollPreview();
        } catch (err) {
          triggerAlertModal('Error', err.message);
        }
      }
    });
  };

  // Fetch Company & Gazetted Holidays
  const fetchHolidays = async () => {
    if (!token) return;
    try {
      const res = await fetch(`${API_BASE}/holidays`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) {
        setHolidaysList(await res.json());
      }
    } catch (e) {
      console.error(e);
    }
  };

  // Add / Update Holiday (Super Admin Only)
  const handleSaveHoliday = async (e) => {
    e.preventDefault();
    if (user?.role !== 'super_admin') {
      triggerAlertModal('Unauthorized', 'Only Super Administrator has permission to add or modify holidays.');
      return;
    }
    const errs = {};
    if (!newHoliday.date) errs.date = 'Holiday Date is required';
    if (!newHoliday.title?.trim()) errs.title = 'Holiday Title is required';
    else {
      const titleErr = validateAlphabetField(newHoliday.title, 'Holiday Title');
      if (titleErr) errs.title = titleErr;
    }
    if (newHoliday.description?.trim() && !/^[A-Za-z0-9\s]+$/.test(newHoliday.description.trim())) {
      errs.description = 'Reason must not contain special characters';
    }
    if (Object.keys(errs).length > 0) {
      setHolidayErrors(errs);
      return;
    }
    try {
      const res = await fetch(`${API_BASE}/holidays`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify({
          ...newHoliday,
          title: newHoliday.title.trim(),
          description: newHoliday.description ? newHoliday.description.trim() : ''
        })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to save holiday');
      triggerNotify(`Holiday "${newHoliday.title}" saved successfully!`);
      setHolidayModal(false);
      setHolidayErrors({});
      setNewHoliday({ date: '2026-10-15', title: '', type: 'Company Holiday', description: '' });
      fetchHolidays();
    } catch (err) {
      triggerAlertModal('Error', err.message);
    }
  };

  // Delete Holiday (Super Admin Only)
  const handleDeleteHoliday = async (id, title) => {
    if (user?.role !== 'super_admin') {
      triggerAlertModal('Unauthorized', 'Only Super Administrator has permission to delete holidays.');
      return;
    }
    setConfirmDialog({
      title: 'Delete Holiday',
      message: `Are you sure you want to delete "${title}" from the corporate calendar?`,
      confirmLabel: 'Delete Holiday',
      confirmStyle: 'danger',
      onConfirm: async () => {
        try {
          const res = await fetch(`${API_BASE}/holidays/${id}`, {
            method: 'DELETE',
            headers: { Authorization: `Bearer ${token}` }
          });
          if (res.ok) {
            triggerNotify(`Deleted holiday "${title}".`);
            fetchHolidays();
          }
        } catch (e) {
          console.error(e);
        } finally {
          setConfirmDialog(null);
        }
      }
    });
  };

  // Manual Biometric Punch / Attendance Adjustment
  const handleSaveAttendanceAdjustment = async (e) => {
    e.preventDefault();
    if (!hasPerm('attendance_tracking') && !hasPerm('breaks_lunch_tracking')) {
      triggerAlertModal('Unauthorized', 'You do not have permission to alter attendance or biometric punches.');
      return;
    }
    const cleanRemarks = String(attendanceAdjustmentModal.remarks || '').trim();
    if (cleanRemarks && !/^[A-Za-z0-9\s]+$/.test(cleanRemarks)) {
      setAttendanceRemarksError('Remarks must not contain special characters');
      return;
    }
    try {
      const res = await fetch(`${API_BASE}/attendance/update-day`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify({
          emp_code: attendanceAdjustmentModal.emp_code,
          date: attendanceAdjustmentModal.date,
          day_name: attendanceAdjustmentModal.day_name,
          in_time: attendanceAdjustmentModal.in_time,
          lunch_out: attendanceAdjustmentModal.lunch_out,
          lunch_in: attendanceAdjustmentModal.lunch_in,
          out_time: attendanceAdjustmentModal.out_time,
          lunch_duration_mins: Number(attendanceAdjustmentModal.lunch_duration_mins || 0),
          normal_duty_hrs: Number(attendanceAdjustmentModal.normal_duty_hrs || 9),
          ot_hours: Number(attendanceAdjustmentModal.ot_hours || 0),
          less_duty_hours: Number(attendanceAdjustmentModal.less_duty_hours || 0),
          status: attendanceAdjustmentModal.status,
          remarks: cleanRemarks
        })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to update attendance');
      triggerNotify(`Updated attendance for ${attendanceAdjustmentModal.date}!`);
      setAttendanceAdjustmentModal(null);
      setAttendanceRemarksError('');
      fetchAttendance();
      fetchDashboardOverview();
    } catch (err) {
      triggerAlertModal('Error', err.message);
    }
  };

  // Fetch Payroll Calculation
  const fetchPayrollPreview = async () => {
    if (!token || !selectedEmp || (!hasPerm('monthly_deductions_payroll') && !hasPerm('pf_esi_calculating') && user?.role !== 'super_admin')) {
      setPayrollPreview(null);
      return;
    }
    setPayrollLoading(true);
    setPayrollSuccessMsg('');
    try {
      const res = await fetch(`${API_BASE}/payroll/calculate?emp_code=${selectedEmp}&month_year=${selectedMonth}`, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) {
        const data = await res.json();
        setPayrollPreview(data);
        setPayrollLoading(false);
        return;
      }
    } catch (e) {
      console.error(e);
    }
    
    // Robust client-side fallback if backend calculation endpoint fails or is blocked
    const currEmp = employees.find(e => e.emp_code === selectedEmp);
    if (currEmp) {
      const bSal = Number(currEmp.base_salary || 25000);
      const pf = Math.round(bSal * 0.12);
      const esi = Math.round(bSal * 0.0075);
      const daysInM = 31;
      setPayrollPreview({
        employee: currEmp,
        month_year: selectedMonth,
        daysInMonth: daysInM,
        stats: {
          presentDays: 26,
          holidays: 2,
          sundays: 4,
          leaveDays: 0,
          absentDays: 0,
          totalLOPDays: 0,
          otHours: 0,
          lessDutyHours: 0
        },
        breakdown: {
          baseSalary: bSal,
          dailyRate: Math.round(bSal / daysInM),
          hourlyRate: Math.round(bSal / (daysInM * 8)),
          otAmount: 0,
          pfDeduction: pf,
          esiDeduction: esi,
          loanAdvanceDeduction: 0,
          lessDutyDeduction: 0,
          lopDeduction: 0,
          grossEarnings: bSal,
          totalDeductions: pf + esi,
          netPayable: bSal - (pf + esi)
        }
      });
    }
    setPayrollLoading(false);
  };

  // Finalize & Store Month End Payroll Deductions
  const handleFinalizePayroll = async () => {
    if (!payrollPreview) return;
    try {
      const res = await fetch(`${API_BASE}/payroll/finalize`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify({
          emp_code: payrollPreview.employee.emp_code,
          month_year: payrollPreview.month_year,
          base_salary: payrollPreview.breakdown.baseSalary,
          total_days_in_month: payrollPreview.daysInMonth,
          working_days: 26,
          present_days: payrollPreview.stats.presentDays,
          holidays: payrollPreview.stats.holidays,
          sundays: payrollPreview.stats.sundays,
          leave_days: payrollPreview.stats.leaveDays,
          absent_days: payrollPreview.stats.absentDays,
          total_ot_hours: payrollPreview.stats.otHours,
          total_less_duty_hours: payrollPreview.stats.lessDutyHours,
          ot_amount: payrollPreview.breakdown.otAmount,
          less_duty_deduction: payrollPreview.breakdown.lessDutyDeduction,
          pf_deduction: payrollPreview.breakdown.pfDeduction,
          esi_deduction: payrollPreview.breakdown.esiDeduction,
          loan_advance_deduction: payrollPreview.breakdown.loanAdvanceDeduction,
          other_deductions: payrollPreview.breakdown.absentDeduction,
          net_payable_salary: payrollPreview.breakdown.netPayable
        })
      });
      const data = await res.json();
      if (res.ok) {
        setPayrollSuccessMsg(`Month-End Deductions Finalized & Officially Sent to Super Admin!`);
        triggerNotify(`Deductions finalized & submitted to Super Admin for ${payrollPreview.employee.name} (${payrollPreview.month_year})`);
        fetchPayrollHistory();
        fetchLoans();
      } else {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.error || 'Failed to submit deductions to Super Admin');
      }
    } catch (e) {
      console.error(e);
    }
  };

  // Fetch Payroll History
  const fetchPayrollHistory = async () => {
    if (!token || (!hasPerm('monthly_deductions_payroll') && !hasPerm('pf_esi_calculating') && user?.role !== 'super_admin')) return;
    try {
      // If an employee is selected, fetch their history; otherwise fetch all stored slips
      const url = selectedEmp ? `${API_BASE}/payroll/history?emp_code=${selectedEmp}` : `${API_BASE}/payroll/history`;
      const res = await fetch(url, {
        headers: { Authorization: `Bearer ${token}` }
      });
      if (res.ok) {
        setPayrollHistory(await res.json());
      }
    } catch (e) {
      console.error(e);
    }
  };

  // ================= EXCEL EXPORT & IMPORT (SUPER ADMIN ONLY) =================
  const handleExportEmployeesExcel = () => {
    if (!employees || employees.length === 0) {
      triggerAlertModal('Notice', 'No employees available to export.');
      return;
    }
    const exportData = employees.map(emp => ({
      'Employee Code': emp.emp_code,
      'Full Name': emp.name,
      'Department': emp.department,
      'Designation': emp.designation,
      'Date of Joining': emp.date_of_joining,
      'Base Salary': emp.base_salary,
      'Mobile Phone': emp.phone,
      'Official Email': emp.email,
      'Status': emp.status || 'Active',
      'CL Balance': emp.cl_balance || 12,
      'Date of Birth': emp.dob || '',
      'Gender': emp.gender || '',
      'Blood Group': emp.blood_group || '',
      'Emergency Contact': emp.emergency_contact || '',
      'Residential Address': emp.address || '',
      'PAN Number': emp.pan_number || '',
      'Aadhaar Number': emp.aadhaar_number || '',
      'PF Number': emp.pf_number || '',
      'UAN Number': emp.uan_number || '',
      'ESI Number': emp.esi_number || '',
      'Bank Name': emp.bank_name || '',
      'Account Number': emp.account_number || '',
      'IFSC Code': emp.ifsc_code || '',
      'Branch Location': emp.branch_name || ''
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Employees');
    XLSX.writeFile(workbook, `Guptha_Offset_Printers_Employees_${new Date().toISOString().split('T')[0]}.xlsx`);
    triggerNotify('Exported employee directory to Excel successfully!');
  };

  const handleImportEmployeesExcel = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const rawJson = XLSX.utils.sheet_to_json(ws);

        if (!rawJson || rawJson.length === 0) {
          triggerAlertModal('Error', 'The selected Excel sheet contains no rows.');
          return;
        }

        // Standardize dynamic column header mapping
        const mappedEmployees = rawJson.map(row => {
          const findVal = (possibleKeys) => {
            for (const k of Object.keys(row)) {
              const clean = k.toLowerCase().replace(/[^a-z0-9]/g, '');
              for (const pk of possibleKeys) {
                if (clean.includes(pk)) return row[k];
              }
            }
            return '';
          };

          return {
            emp_code: findVal(['empcode', 'employeecode', 'code', 'id']) || '',
            name: findVal(['fullname', 'name', 'employeename']) || '',
            department: findVal(['department', 'dept']) || 'General Operations',
            designation: findVal(['designation', 'role', 'title', 'position']) || 'Staff Associate',
            date_of_joining: findVal(['dateofjoining', 'joiningdate', 'doj']) || new Date().toISOString().split('T')[0],
            base_salary: Number(findVal(['basesalary', 'salary', 'basic'])) || 15000,
            phone: String(findVal(['mobile', 'phone', 'contact']) || ''),
            email: findVal(['email', 'mail']) || '',
            cl_balance: Number(findVal(['clbalance', 'cl', 'leave'])) || 12,
            dob: findVal(['dob', 'dateofbirth', 'birth']) || '',
            gender: findVal(['gender', 'sex']) || 'Other',
            blood_group: findVal(['blood', 'bloodgroup']) || 'O+',
            emergency_contact: String(findVal(['emergency', 'emergencycontact']) || ''),
            address: findVal(['address', 'residence']) || '',
            pan_number: findVal(['pan', 'pannumber']) || '',
            aadhaar_number: String(findVal(['aadhaar', 'aadhar', 'aadharnumber']) || ''),
            pf_number: findVal(['pf', 'pfnumber']) || '',
            uan_number: String(findVal(['uan', 'uannumber']) || ''),
            esi_number: String(findVal(['esi', 'esinumber']) || ''),
            bank_name: findVal(['bank', 'bankname']) || '',
            account_number: String(findVal(['account', 'accountnumber', 'accno']) || ''),
            ifsc_code: findVal(['ifsc', 'ifsccode']) || '',
            branch_name: findVal(['branch', 'branchlocation']) || ''
          };
        }).filter(item => item.name || item.emp_code);

        if (mappedEmployees.length === 0) {
          triggerAlertModal('Error', 'Could not parse valid employee rows from the spreadsheet.');
          return;
        }

        const res = await fetch(`${API_BASE}/employees/bulk-import`, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${token}`
          },
          body: JSON.stringify({ employees: mappedEmployees })
        });
        const data = await res.json();
        if (res.ok) {
          triggerNotify(`Excel Import Complete! Processed ${data.importedCount} employees.`);
          fetchEmployees();
          fetchDashboardOverview();
        } else {
          triggerAlertModal('Import Error', data.error || 'Failed to import employee records');
        }
      } catch (err) {
        console.error(err);
        triggerAlertModal('Import Exception', `Unable to parse Excel file: ${err.message}`);
      } finally {
        e.target.value = null;
      }
    };
    reader.readAsBinaryString(file);
  };

  // Update employee details (Edit Employee)
  const handleUpdateEmployee = async (e) => {
    e.preventDefault();
    if (!editingEmp) return;
    const errs = validateEditEmployee(editFormData);
    if (Object.keys(errs).length > 0) {
      setEditEmpErrors(errs);
      return;
    }
    setIsUpdatingEmp(true);
    try {
      const res = await fetch(`${API_BASE}/employees/${editingEmp.emp_code}`, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify(editFormData)
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to update employee');
      triggerNotify(`Updated details for employee ${editFormData.name} (${editingEmp.emp_code})!`);
      setEditingEmp(null);
      setEditEmpErrors({});
      fetchEmployees();
      fetchDashboardOverview();
      if (profileModalEmp && profileModalEmp.emp_code === editingEmp.emp_code) {
        setProfileModalEmp({ ...profileModalEmp, ...editFormData });
      }
    } catch (err) {
      alert(err.message);
    } finally {
      setIsUpdatingEmp(false);
    }
  };

  // Handler to update CL Balance
  const handleUpdateClBalance = async (empCode, newBalance) => {
    setIsUpdatingCl(true);
    try {
      const res = await fetch(`${API_BASE}/employees/${empCode}/cl-balance`, {
        method: 'PATCH',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify({ cl_balance: Number(newBalance) })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to update CL balance');
      
      triggerNotify(`Updated CL Balance for employee ${empCode} to ${newBalance} Days!`);
      setEditingClEmp(null);
      // Update local state immediately
      setEmployees(prev => prev.map(e => e.emp_code === empCode ? { ...e, cl_balance: Number(newBalance) } : e));
      if (attendanceData && attendanceData.employee?.emp_code === empCode) {
        setAttendanceData({
          ...attendanceData,
          employee: { ...attendanceData.employee, cl_balance: Number(newBalance) },
          summary: { ...attendanceData.summary, cl_balance: Number(newBalance) }
        });
      }
    } catch (err) {
      triggerAlertModal('Error Updating CL Balance', err.message);
    } finally {
      setIsUpdatingCl(false);
    }
  };

  // Toggle Employee Active/Inactive Status
  const handleToggleEmployeeStatus = (emp) => {
    const newStatus = emp.status === 'Active' ? 'Inactive' : 'Active';
    const actionLabel = newStatus === 'Active' ? 'Activate' : 'Deactivate';

    setConfirmDialog({
      title: `${actionLabel} Employee`,
      message: `Are you sure you want to ${actionLabel.toLowerCase()} employee ${emp.name} (${emp.emp_code})?`,
      confirmLabel: `${actionLabel} Employee`,
      confirmStyle: newStatus === 'Active' ? 'primary' : 'warning',
      onConfirm: async () => {
        try {
          const res = await fetch(`${API_BASE}/employees/${emp.emp_code}/status`, {
            method: 'PATCH',
            headers: {
              'Content-Type': 'application/json',
              Authorization: `Bearer ${token}`
            },
            body: JSON.stringify({ status: newStatus })
          });
          if (res.ok) {
            triggerNotify(`Employee ${emp.name} is now ${newStatus}`);
            fetchEmployees();
            fetchDashboardOverview();
            if (profileModalEmp && profileModalEmp.emp_code === emp.emp_code) {
              setProfileModalEmp({ ...profileModalEmp, status: newStatus });
            }
          }
        } catch (e) {
          console.error(e);
        } finally {
          setConfirmDialog(null);
        }
      }
    });
  };

  // Permanently Delete Employee
  const handleDeleteEmployee = (emp) => {
    setConfirmDialog({
      title: 'Permanent Deletion Warning',
      message: `Are you sure you want to completely DELETE employee ${emp.name} (${emp.emp_code}) and their associated biometric attendance, payroll, and loan records? This action cannot be reversed.`,
      confirmLabel: 'Permanently Delete',
      confirmStyle: 'danger',
      onConfirm: async () => {
        try {
          const res = await fetch(`${API_BASE}/employees/${emp.emp_code}`, {
            method: 'DELETE',
            headers: { Authorization: `Bearer ${token}` }
          });
          if (res.ok) {
            triggerNotify(`Employee ${emp.name} (${emp.emp_code}) was permanently deleted.`);
            if (profileModalEmp && profileModalEmp.emp_code === emp.emp_code) {
              setProfileModalEmp(null);
            }
            if (editingEmp && editingEmp.emp_code === emp.emp_code) {
              setEditingEmp(null);
            }
            fetchEmployees();
            fetchDashboardOverview();
          }
        } catch (e) {
          console.error(e);
        } finally {
          setConfirmDialog(null);
        }
      }
    });
  };

  // Update existing Sub-Admin
  const handleUpdateAdmin = async (e) => {
    e.preventDefault();
    if (!editingAdmin) return;
    const errs = {};
    if (!editAdminForm.name?.trim()) errs.name = 'Admin Name is required';
    else {
      const nameErr = validateAlphabetField(editAdminForm.name, 'Admin Name');
      if (nameErr) errs.name = nameErr;
    }
    if (!editAdminForm.username?.trim()) errs.username = 'Official Mail ID is required';
    else {
      const emailErr = validateOfficialEmailField(String(editAdminForm.username).trim());
      if (emailErr) errs.username = emailErr;
    }
    if (Object.keys(errs).length > 0) {
      setEditAdminErrors(errs);
      return;
    }
    setIsUpdatingAdmin(true);
    try {
      const payload = {
        name: editAdminForm.name.trim(),
        username: editAdminForm.username.trim(),
        permissions: editAdminForm.permissions
      };
      if (editAdminForm.password && editAdminForm.password.trim() !== '') {
        payload.password = editAdminForm.password.trim();
      }

      const res = await fetch(`${API_BASE}/admins/${editingAdmin.id}`, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${token}`
        },
        body: JSON.stringify(payload)
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to update admin');
      triggerNotify(`Permissions & details updated for Admin '${editAdminForm.name}'!`);
      setEditingAdmin(null);
      setEditAdminErrors({});
      fetchAdmins();
    } catch (err) {
      triggerAlert('Error Updating Admin', err.message);
    } finally {
      setIsUpdatingAdmin(false);
    }
  };

  // Delete Sub-Admin confirmation
  const handleDeleteAdmin = (adm) => {
    setConfirmDialog({
      title: 'Revoke Admin Privileges',
      message: `Are you sure you want to remove sub-admin access for ${adm.name} (@${adm.username})? They will no longer be able to log in.`,
      confirmLabel: 'Remove Admin Access',
      confirmStyle: 'danger',
      onConfirm: async () => {
        try {
          await fetch(`${API_BASE}/admins/${adm.id}`, {
            method: 'DELETE',
            headers: { Authorization: `Bearer ${token}` }
          });
          fetchAdmins();
          triggerNotify(`Admin access revoked for ${adm.name}`);
        } catch (e) {
          console.error(e);
        } finally {
          setConfirmDialog(null);
        }
      }
    });
  };

  // Load data upon authentication
  useEffect(() => {
    if (token) {
      fetchEmployees();
      fetchDashboardOverview();
      fetchBiometricData();
      fetchHolidays();
      fetchLoans();
      if (user?.role === 'super_admin') fetchAdmins();

      // Guard activeTab if non-super-admin is currently on overview
      if (user && user.role !== 'super_admin' && activeTab === 'overview') {
        const p = normalizePermissions(user.permissions || []);
        if (p.includes('reports_and_slips')) {
          setActiveTab('reports');
        } else if (p.includes('leave_cl_balance') && !p.includes('attendance_tracking')) {
          setActiveTab('leaves');
        } else if (p.includes('payroll_management')) {
          setActiveTab('payroll');
        } else if (p.includes('attendance_tracking')) {
          setActiveTab('attendance');
        } else {
          setActiveTab('employees');
        }
      }
    }
  }, [token, user]);

  useEffect(() => {
    if (token) {
      fetchAttendance();
      fetchLoans();
      fetchPayrollPreview();
      fetchPayrollHistory();
    }
  }, [selectedEmp, selectedMonth, token]);

  const filteredEmployees = employees.filter(e =>
    e.name.toLowerCase().includes(searchEmployeeQuery.toLowerCase()) ||
    e.emp_code.toLowerCase().includes(searchEmployeeQuery.toLowerCase()) ||
    (e.department && e.department.toLowerCase().includes(searchEmployeeQuery.toLowerCase()))
  );

  // If not logged in, show High-End Enterprise Split Login Screen
  if (!token || !user) {
    return (
      <div className="login-stage-container">
        <ParticleBackground />
        {/* Ambient Floating Particles */}
        <div className="login-particle-network">
          <div className="login-orb-1"></div>
          <div className="login-orb-2"></div>
          <div className="login-orb-3"></div>
          <div className="login-speck ls-1"></div>
          <div className="login-speck ls-2"></div>
          <div className="login-speck ls-3"></div>
          <div className="login-speck ls-4"></div>
          <div className="login-speck ls-5"></div>
        </div>

        <div className="enterprise-login-split-card modal-animate-in">
          {/* Left Branded Showcase Panel */}
          <div className="login-brand-panel">
            <div style={{ position: 'relative', zIndex: 2 }}>
              <div className="brand-emblem-badge">
                <img
                  src={`${import.meta.env.BASE_URL}logo.jpg`}
                  alt="Guptha Offset Printers Logo"
                  style={{ width: '44px', height: '44px', borderRadius: '8px', objectFit: 'contain' }}
                />
                <div>
                  <div style={{ fontSize: '0.98rem', fontWeight: 900, color: '#07549A', letterSpacing: '-0.02em', lineHeight: 1.1 }}>
                    GUPTHA <span style={{ color: '#39B54A' }}>OFFSET</span>
                  </div>
                  <div style={{ fontSize: '0.62rem', fontWeight: 700, color: '#68788D', letterSpacing: '0.04em' }}>
                    PRINTERS • HRMS SUITE
                  </div>
                </div>
              </div>

              <div style={{ marginTop: '48px' }}>
                <span style={{
                  display: 'inline-block',
                  padding: '4px 10px',
                  borderRadius: '20px',
                  background: 'rgba(255, 240, 0, 0.2)',
                  border: '1px solid rgba(255, 240, 0, 0.4)',
                  color: '#FFF000',
                  fontSize: '0.72rem',
                  fontWeight: 800,
                  textTransform: 'uppercase',
                  letterSpacing: '0.06em',
                  marginBottom: '14px'
                }}>
                  Enterprise Workforce Portal
                </span>
                <h1 style={{ fontSize: '1.9rem', fontWeight: 900, color: '#FFFFFF', letterSpacing: '-0.025em', lineHeight: 1.25 }}>
                  GUPTHA OFFSET PRINTERS
                </h1>
                <p style={{ color: '#FFF000', fontSize: '1.05rem', fontWeight: 700, fontStyle: 'italic', marginTop: '6px' }}>
                  
                </p>
                <p style={{ color: '#EBF5FC', fontSize: '0.86rem', marginTop: '14px', lineHeight: 1.6, maxWidth: '360px', opacity: 0.9 }}>
                  Centralized biometric attendance synchronization, statutory PF/ESI payroll computations, and shift analytics.
                </p>
              </div>
            </div>

            {/* Bottom Facility & Compliance Footer in Left Panel */}
            <div style={{ position: 'relative', zIndex: 2, paddingTop: '24px', borderTop: '1px solid rgba(255, 255, 255, 0.15)', display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: '0.74rem', opacity: 0.85 }}>
              <div>
                <span style={{ fontWeight: 700 }}>Visveshwara Nagar</span> • Mysuru, Karnataka
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                <span style={{ width: '7px', height: '7px', borderRadius: '50%', background: '#39B54A', boxShadow: '0 0 8px #39B54A' }}></span>
                <span>System Online</span>
              </div>
            </div>
          </div>

          {/* Right Authentication Form Panel */}
          <div className="login-form-panel">
            <div style={{ marginBottom: '26px' }}>
              <h2 style={{ fontSize: '1.45rem', fontWeight: 800, color: '#172B45', letterSpacing: '-0.02em' }}>
                Sign In to Portal
              </h2>
              <p style={{ color: '#68788D', fontSize: '0.84rem', marginTop: '4px' }}>
                Enter your administrative credentials to access your dashboard.
              </p>
            </div>

            {loginError && (
              <div style={{ background: '#FFF1F2', border: '1px solid #FECDD3', borderRadius: '10px', padding: '11px 14px', marginBottom: '20px', color: '#BE123C', fontSize: '0.82rem', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <AlertTriangle size={17} />
                <span style={{ fontWeight: 600 }}>{loginError}</span>
              </div>
            )}

            <form onSubmit={handleLogin} style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '0.76rem', fontWeight: 700, color: '#172B45', marginBottom: '6px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                  Username / Admin ID
                </label>
                <input
                  type="text"
                  value={loginUsername}
                  onChange={(e) => setLoginUsername(e.target.value)}
                  required
                  className="login-field-input"
                  placeholder="e.g. superadmin"
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.76rem', fontWeight: 700, color: '#172B45', marginBottom: '6px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                  Password
                </label>
                <input
                  type="password"
                  value={loginPassword}
                  onChange={(e) => setLoginPassword(e.target.value)}
                  required
                  className="login-field-input"
                  placeholder="••••••••••••"
                />
              </div>

              <button
                type="submit"
                disabled={isLoggingIn}
                className="login-submit-btn"
                style={{ marginTop: '8px' }}
              >
                {isLoggingIn ? <RefreshCw className="animate-spin" size={18} /> : <ShieldCheck size={18} />}
                <span>{isLoggingIn ? 'Authenticating...' : 'Sign In to Portal'}</span>
              </button>
            </form>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="workspace-grid-bg" style={{ display: 'flex', position: 'relative' }}>
      <ParticleBackground />
      {/* ================= LEFT SIDEBAR (GUPTHA OFFSET PRINTERS BESPOKE EXECUTIVE SUITE) ================= */}
      <div className="dark-sidebar" style={{ width: '276px', height: '100%', display: 'flex', flexDirection: 'column', flexShrink: 0, overflow: 'hidden', position: 'relative', zIndex: 3 }}>
        {/* Ambient Motion Particles */}
        <div className="sidebar-particle-container">
          <div className="particle-speck speck-1"></div>
          <div className="particle-speck speck-2"></div>
          <div className="particle-speck speck-3"></div>
        </div>

        {/* Brand Emblem & Logo Presentation */}
        <div style={{ padding: '10px 14px 8px 14px', flexShrink: 0, zIndex: 1 }}>
          <div className="guptha-emblem-card" onClick={() => setActiveTab('employees')} title="Guptha Offset Printers - HRMS" style={{ padding: '9px 12px', borderRadius: '12px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
              <div style={{ width: '42px', height: '34px', borderRadius: '7px', background: '#FFFFFF', padding: '2px', border: '1px solid rgba(255, 255, 255, 0.25)', display: 'flex', alignItems: 'center', justifyContent: 'center', boxShadow: '0 2px 8px rgba(0, 0, 0, 0.2)' }}>
                <img
                  src={`${import.meta.env.BASE_URL}logo.jpg`}
                  alt="Guptha Offset Printers Logo"
                  style={{ width: '100%', height: '100%', objectFit: 'contain', display: 'block' }}
                />
              </div>
              <div style={{ overflow: 'hidden' }}>
                <div style={{ fontSize: '0.96rem', fontWeight: 900, color: '#FFFFFF', letterSpacing: '-0.02em', lineHeight: 1.15, textTransform: 'uppercase' }}>
                  GUPTHA <span style={{ color: '#4ADE80' }}>OFFSET</span>
                </div>
                <div style={{ fontSize: '0.6rem', color: '#BAE6FD', fontWeight: 800, letterSpacing: '0.04em', textTransform: 'uppercase', marginTop: '1px' }}>
                  PRINTERS & PACKAGING
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Refined Executive Divider */}
        <div style={{ height: '1px', background: 'rgba(255, 255, 255, 0.1)', margin: '0 14px', flexShrink: 0, zIndex: 1 }}></div>

        {/* Current User Profile Card */}
        <div style={{ margin: '8px 14px 4px 14px', flexShrink: 0, zIndex: 1 }}>
          <div style={{
            padding: '8px 11px',
            background: 'linear-gradient(145deg, rgba(255, 255, 255, 0.09) 0%, rgba(0, 168, 204, 0.08) 100%)',
            borderRadius: '12px',
            border: '1px solid rgba(125, 211, 252, 0.22)',
            boxShadow: '0 6px 16px rgba(0, 0, 0, 0.18)',
            display: 'flex',
            alignItems: 'center',
            gap: '10px'
          }}>
            <div style={{ position: 'relative', flexShrink: 0 }}>
              <div style={{
                width: '36px',
                height: '36px',
                borderRadius: '10px',
                background: user.role === 'super_admin'
                  ? 'linear-gradient(135deg, #0EA5E9 0%, #0D9488 100%)'
                  : 'linear-gradient(135deg, #3B82F6 0%, #1D4ED8 100%)',
                color: '#FFFFFF',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                fontWeight: 800,
                fontSize: '0.86rem',
                letterSpacing: '0.03em',
                border: '1px solid rgba(255, 255, 255, 0.25)',
                boxShadow: '0 3px 10px rgba(14, 165, 233, 0.35)'
              }}>
                {(user.name || 'U').trim().split(/\s+/).map(w => w[0]).slice(0, 2).join('').toUpperCase()}
              </div>
              <span
                title="Active Session"
                style={{
                  position: 'absolute',
                  bottom: '-2px',
                  right: '-2px',
                  width: '10px',
                  height: '10px',
                  borderRadius: '50%',
                  background: '#22C55E',
                  border: '2px solid #0F263D',
                  boxShadow: '0 0 6px rgba(34, 197, 94, 0.7)'
                }}
              />
            </div>

            <div style={{ overflow: 'hidden', flex: 1, minWidth: 0 }}>
              <div style={{
                fontSize: '0.84rem',
                fontWeight: 700,
                color: '#FFFFFF',
                whiteSpace: 'nowrap',
                textOverflow: 'ellipsis',
                overflow: 'hidden',
                lineHeight: 1.2
              }}>
                {user.name}
              </div>

              <div style={{
                fontSize: '0.68rem',
                color: '#94A3B8',
                whiteSpace: 'nowrap',
                textOverflow: 'ellipsis',
                overflow: 'hidden',
                marginTop: '1px'
              }}>
                @{user.username}
              </div>

              <div style={{ marginTop: '3px' }}>
                <span style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '4px',
                  fontSize: '0.64rem',
                  padding: '1px 7px',
                  borderRadius: '6px',
                  background: user.role === 'super_admin' ? 'rgba(14, 165, 233, 0.2)' : 'rgba(20, 184, 166, 0.2)',
                  color: user.role === 'super_admin' ? '#7DD3FC' : '#5EEAD4',
                  fontWeight: 700,
                  border: user.role === 'super_admin' ? '1px solid rgba(56, 189, 248, 0.35)' : '1px solid rgba(45, 212, 191, 0.35)'
                }}>
                  <ShieldCheck size={10} />
                  {user.role === 'super_admin' ? 'Super Admin' : 'Sub-Admin'}
                </span>
              </div>
            </div>
          </div>
        </div>

        {/* Executive Navigation Groupings with Professional Vector Icons */}
        <div className="sidebar-nav-scroll" style={{ flex: 1, minHeight: 0, padding: '2px 10px 6px 10px', display: 'flex', flexDirection: 'column', gap: '2px', overflowY: 'auto', zIndex: 1 }}>
          
          {/* Workspace: Visible only for Super Admin who has Overview */}
          {user?.role === 'super_admin' && (
            <>
              <div className="nav-section-title">
                <span>Workspace</span>
              </div>
              <button
                onClick={() => {
                  setActiveTab('overview');
                  fetchEmployees();
                  fetchDashboardOverview();
                }}
                className={`nav-executive-btn nav-overview ${activeTab === 'overview' ? 'active' : ''}`}
              >
                <span className="active-pillar"></span>
                <div className="nav-icon-box">
                  <LayoutDashboard size={17} />
                </div>
                <span style={{ flex: 1 }}>Overview</span>
              </button>
            </>
          )}

          {/* Workforce & Shifts: Only show category header if at least one sub-item is permitted */}
          {(user?.role === 'super_admin' || hasPerm('attendance_tracking') || hasPerm('leave_cl_balance')) && (
            <>
              <div className="nav-section-title" style={{ marginTop: '2px' }}>
                <span>Workforce & Shifts</span>
              </div>

              {(user?.role === 'super_admin' || hasPerm('attendance_tracking')) && (
                <button
                  onClick={() => {
                    setActiveTab('employees');
                    fetchEmployees();
                  }}
                  className={`nav-executive-btn nav-employees ${activeTab === 'employees' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <Users size={17} />
                  </div>
                  <span style={{ flex: 1 }}>All Employees Directory</span>
                </button>
              )}

              {hasPerm('attendance_tracking') && (
                <button
                  onClick={() => setActiveTab('attendance')}
                  className={`nav-executive-btn nav-attendance ${activeTab === 'attendance' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <Clock size={17} />
                  </div>
                  <span style={{ flex: 1 }}>Biometric Attendance Register</span>
                </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('leave_cl_balance')) && (
                <button
                  onClick={() => setActiveTab('leaves')}
                  className={`nav-executive-btn nav-leaves ${activeTab === 'leaves' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <Coffee size={17} />
                  </div>
                  <span style={{ flex: 1 }}>CL & Leave Balance Tracker</span>
                </button>
              )}

              {user?.role === 'super_admin' && (
                <button
                  onClick={() => setActiveTab('biometric')}
                  className={`nav-executive-btn nav-biometric ${activeTab === 'biometric' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <Cpu size={17} />
                  </div>
                  <span style={{ flex: 1 }}>Biometric Machines & Sync</span>
                </button>
              )}
            </>
          )}

          {/* Financials & Reports: Only show category header if at least one sub-item is permitted */}
          {(user?.role === 'super_admin' || hasPerm('payroll_management') || hasPerm('reports_and_slips')) && (
            <>
              <div className="nav-section-title" style={{ marginTop: '2px' }}>
                <span>Financials & Reports</span>
              </div>

              {(user?.role === 'super_admin' || hasPerm('payroll_management')) && (
                <button
                  onClick={() => setActiveTab('loans')}
                  className={`nav-executive-btn nav-loans ${activeTab === 'loans' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <BadgeDollarSign size={17} />
                  </div>
                  <span style={{ flex: 1 }}>Loans & Month Deductions</span>
                </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('payroll_management')) && (
                <button
                  onClick={() => setActiveTab('payroll')}
                  className={`nav-executive-btn nav-payroll ${activeTab === 'payroll' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <Receipt size={17} />
                  </div>
                  <span style={{ flex: 1 }}>Month-End Payroll & Slips</span>
                </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('reports_and_slips')) && (
                <button
                  onClick={() => setActiveTab('reports')}
                  className={`nav-executive-btn nav-reports ${activeTab === 'reports' ? 'active' : ''}`}
                >
                  <span className="active-pillar"></span>
                  <div className="nav-icon-box">
                    <FileText size={17} />
                  </div>
                  <span style={{ flex: 1 }}>Standardized PDF Reports</span>
                </button>
              )}
            </>
          )}

          {/* Super Admin Access Control Panel */}
          {user?.role === 'super_admin' && (
            <>
              <div className="nav-section-title" style={{ marginTop: '2px' }}>
                <span>Governance</span>
              </div>
              <button
                onClick={() => setActiveTab('admins')}
                className={`nav-executive-btn nav-admins ${activeTab === 'admins' ? 'active' : ''}`}
              >
                <span className="active-pillar"></span>
                <div className="nav-icon-box">
                  <UserCog size={17} />
                </div>
                <span style={{ flex: 1 }}>Create Admins & Roles</span>
              </button>
            </>
          )}
        </div>

        {/* Sidebar Footer Logout */}
        <div style={{ padding: '10px 14px', flexShrink: 0, borderTop: '1px solid rgba(255, 255, 255, 0.1)', background: 'rgba(9, 20, 35, 0.55)', zIndex: 1 }}>
          <button
            onClick={handleLogout}
            style={{
              width: '100%',
              padding: '9px',
              borderRadius: '9px',
              background: 'rgba(225, 29, 72, 0.16)',
              border: '1px solid rgba(244, 63, 94, 0.38)',
              color: '#FDA4AF',
              fontSize: '0.82rem',
              fontWeight: 700,
              cursor: 'pointer',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              gap: '6px',
              transition: 'all 0.18s ease'
            }}
            onMouseEnter={(e) => {
              e.currentTarget.style.background = 'rgba(225, 29, 72, 0.3)';
              e.currentTarget.style.color = '#FFFFFF';
            }}
            onMouseLeave={(e) => {
              e.currentTarget.style.background = 'rgba(225, 29, 72, 0.16)';
              e.currentTarget.style.color = '#FDA4AF';
            }}
          >
            <LogOut size={14} /> Sign Out
          </button>
        </div>
      </div>

      {/* ================= RIGHT MAIN CONTENT AREA ================= */}
      <div style={{ flex: 1, minWidth: 0, height: '100%', display: 'flex', flexDirection: 'column', overflow: 'hidden', position: 'relative', zIndex: 2 }}>
        {/* Official GUPTHA OFFSET PRINTERS Corporate Info Ribbon */}
        <div style={{
          flexShrink: 0,
          background: 'linear-gradient(90deg, #10263D 0%, #0D2461 40%, #176B73 80%, #00A8CC 100%)',
          color: '#FFFFFF',
          padding: '9px 28px',
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: '12px',
          fontSize: '0.78rem',
          boxShadow: '0 2px 10px rgba(16, 38, 61, 0.25)',
          position: 'relative',
          zIndex: 2
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <span style={{ fontWeight: 800, color: '#FFF000', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
              Guptha Offset Printers
            </span>
            <span style={{ opacity: 0.6 }}>•</span>
            <span style={{ opacity: 0.95 }}>
              Visveshwara Nagar, Vidyaranyapura, Mysuru, Karnataka 570008
            </span>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: '18px' }}>
            <span>
              Phone: <strong style={{ color: '#FFF000', fontFamily: 'JetBrains Mono' }}>0821 248 2023</strong>
            </span>
          </div>
        </div>

        {/* Top Control Bar with Quick Access */}
        <div style={{ flexShrink: 0, padding: '12px 24px', background: 'rgba(255, 255, 255, 0.94)', backdropFilter: 'blur(8px)', borderBottom: '1px solid #D7DEE4', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '12px', boxShadow: '0 1px 3px rgba(16, 38, 61, 0.04)', position: 'relative', zIndex: 2 }}>
          <div style={{ display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: '14px', flex: '1 1 auto', minWidth: 0 }}>
            {/* Active Employee Display */}
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px', background: '#F5F8FC', padding: '6px 14px', borderRadius: '10px', border: '1px solid #E2EAF2' }}>
              <UserCheck size={18} color="#0874BD" />
              <div>
                <div style={{ fontSize: '0.68rem', color: '#68788D', fontWeight: 700, textTransform: 'uppercase' }}>Active Selected Staff</div>
                <div style={{ fontSize: '0.9rem', fontWeight: 800, color: selectedEmp ? '#172B45' : '#8A99AD' }}>
                  {selectedEmp ? `${employees.find(e => e.emp_code === selectedEmp)?.name || selectedEmp} (${selectedEmp})` : 'No Staff Selected'}
                </div>
              </div>
            </div>

            {/* Quick Employee Switcher Dropdown */}
            <div>
              <label style={{ display: 'block', fontSize: '0.68rem', color: '#68788D', fontWeight: 700, textTransform: 'uppercase' }}>Quick Switch Employee</label>
              <select
                value={selectedEmp}
                onChange={(e) => setSelectedEmp(e.target.value)}
                style={{ padding: '8px 12px', background: '#F5F8FC', border: '1px solid #CBD7E3', borderRadius: '8px', color: '#172B45', fontSize: '0.85rem', fontWeight: 600, outline: 'none', minWidth: '220px' }}
              >
                <option value="">-- Choose Employee --</option>
                {employees.map(e => (
                  <option key={e.emp_code} value={e.emp_code}>
                    {e.emp_code} - {e.name} ({e.department})
                  </option>
                ))}
              </select>
            </div>

            {/* Universal Employee Search Bar */}
            <div style={{ position: 'relative', width: '240px' }}>
              <label style={{ display: 'block', fontSize: '0.68rem', color: '#68788D', fontWeight: 700, textTransform: 'uppercase', marginBottom: '2px' }}>Search Staff</label>
              <div style={{ position: 'relative' }}>
                <Search size={14} color="#68788D" style={{ position: 'absolute', left: '10px', top: '10px' }} />
                <input
                  type="text"
                  value={searchEmployeeQuery}
                  onChange={(e) => setSearchEmployeeQuery(e.target.value)}
                  placeholder="Emp ID or name..."
                  style={{
                    width: '100%',
                    padding: '7px 10px 7px 30px',
                    background: '#F5F8FC',
                    border: '1px solid #CBD7E3',
                    borderRadius: '8px',
                    color: '#172B45',
                    fontSize: '0.84rem',
                    fontWeight: 600,
                    outline: 'none'
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && filteredEmployees.length > 0) {
                      setSelectedEmp(filteredEmployees[0].emp_code);
                      triggerNotify(`Selected ${filteredEmployees[0].name} (${filteredEmployees[0].emp_code})`);
                    }
                  }}
                />
              </div>
            </div>

            {/* Month Selector */}
            <div>
              <label style={{ display: 'block', fontSize: '0.68rem', color: '#68788D', fontWeight: 700, textTransform: 'uppercase' }}>Payroll Month</label>
              <input
                type="month"
                value={selectedMonth}
                onChange={(e) => setSelectedMonth(e.target.value)}
                style={{ padding: '7px 12px', background: '#F5F8FC', border: '1px solid #CBD7E3', borderRadius: '8px', color: '#172B45', fontSize: '0.85rem', fontWeight: 600, outline: 'none' }}
              />
            </div>
          </div>

          {/* Action Buttons */}
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <button
              onClick={() => setActiveTab('employees')}
              style={{
                padding: '9px 14px',
                borderRadius: '8px',
                background: '#F1F5F9',
                border: '1px solid #CBD5E1',
                color: '#334155',
                fontSize: '0.85rem',
                fontWeight: 700,
                cursor: 'pointer',
                display: 'flex',
                alignItems: 'center',
                gap: '6px'
              }}
            >
              <Users size={16} /> View All Staff Cards
            </button>


          </div>
        </div>

        {/* Global Notification banner */}
        {notification && (
          <div style={{ flexShrink: 0, background: '#ECFDF5', color: '#065F46', borderBottom: '1px solid #A7F3D0', padding: '10px 24px', fontWeight: 700, fontSize: '0.85rem', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <CheckCircle size={18} />
            <span>{notification}</span>
          </div>
        )}

        {/* Main Body */}
        <div ref={mainScrollRef} style={{ padding: '22px 24px 48px 24px', flex: 1, minHeight: 0, overflowY: 'auto', overflowX: 'hidden', position: 'relative', zIndex: 2 }}>
          {/* TAB: EXECUTIVE OVERVIEW DASHBOARD (STRICTLY SUPER ADMIN ONLY) */}
          {activeTab === 'overview' && user?.role === 'super_admin' && (
            <div className="theme-overview" style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '20px' }}>
              {/* Standardized Single Executive Header Banner */}
              <div style={{
                background: 'rgba(255, 255, 255, 0.92)',
                backdropFilter: 'blur(8px)',
                borderRadius: '16px',
                border: '1px solid #D7E3EE',
                padding: '20px 24px',
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                flexWrap: 'wrap',
                gap: '16px',
                boxShadow: '0 2px 10px rgba(16, 38, 61, 0.05)'
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
                  <div style={{
                    width: '48px',
                    height: '48px',
                    borderRadius: '12px',
                    background: 'linear-gradient(135deg, #0874BD 0%, #07549A 100%)',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    color: '#FFFFFF',
                    boxShadow: '0 4px 12px rgba(8, 116, 189, 0.25)',
                    flexShrink: 0
                  }}>
                    <LayoutDashboard size={24} />
                  </div>
                  <div>
                    <h1 style={{ fontSize: '1.5rem', fontWeight: 800, color: '#10263D', letterSpacing: '-0.02em', lineHeight: 1.2 }}>
                      Workforce & Daily Attendance
                    </h1>
                    <p style={{ color: '#5C6875', fontSize: '0.84rem', fontWeight: 500, marginTop: '3px' }}>
                      {new Date().toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}
                    </p>
                  </div>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <span style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    padding: '6px 14px',
                    borderRadius: '20px',
                    background: '#ECFDF5',
                    color: '#065F46',
                    border: '1px solid #A7F3D0',
                    fontSize: '0.78rem',
                    fontWeight: 700
                  }}>
                    <span style={{ width: '8px', height: '8px', borderRadius: '50%', background: '#10B981', display: 'inline-block', boxShadow: '0 0 6px #10B981' }}></span>
                    System Online
                  </span>
                </div>
              </div>

              {/* Standardized 2-Column KPI Cards: Clean Alignment, Professional Spacing & Brand Colors */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(320px, 1fr))', gap: '20px' }}>
                {/* Metric 1: Total Employees — Brand Corporate Blue */}
                <div
                  className="lux-card-interactive"
                  onClick={() => setOverviewDrilldownModal('total_employees')}
                  style={{
                    padding: '24px 26px',
                    borderRadius: '14px',
                    background: 'rgba(255, 255, 255, 0.92)',
                    backdropFilter: 'blur(8px)',
                    border: '1.5px solid #BAE6FD',
                    boxShadow: '0 2px 10px rgba(8, 116, 189, 0.06)',
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                  title="Click to view existing company staff roster"
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <div style={{ width: '36px', height: '36px', borderRadius: '10px', background: '#E0F2FE', color: '#0874BD', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                        <Users size={20} />
                      </div>
                      <span style={{ fontSize: '0.84rem', fontWeight: 800, color: '#0874BD', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                        Total Employees
                      </span>
                    </div>
                    <span style={{ fontSize: '0.72rem', padding: '4px 10px', borderRadius: '8px', background: '#E0F2FE', color: '#0874BD', fontWeight: 700 }}>
                      View Roster →
                    </span>
                  </div>

                  <div style={{ fontSize: '2.6rem', fontWeight: 900, color: '#07549A', lineHeight: 1 }}>
                    {dashboardOverview?.stats?.total_employees ?? employees.length}
                  </div>

                  <div style={{ fontSize: '0.82rem', color: '#68788D', marginTop: '14px', paddingTop: '12px', borderTop: '1px solid #F1F5F9', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                    <span>Registered Staff</span>
                    <strong style={{ color: '#0874BD' }}>{dashboardOverview?.stats?.active_employees ?? employees.length} Active</strong>
                  </div>
                </div>

                {/* Metric 2: Present Today — Official Brand Green */}
                <div
                  className="lux-card-interactive"
                  onClick={() => setOverviewDrilldownModal('present_today')}
                  style={{
                    padding: '24px 26px',
                    borderRadius: '14px',
                    background: 'rgba(255, 255, 255, 0.92)',
                    backdropFilter: 'blur(8px)',
                    border: '1.5px solid #BBF7D0',
                    boxShadow: '0 2px 10px rgba(57, 181, 74, 0.06)',
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                  title="Click to view staff present today"
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <div style={{ width: '36px', height: '36px', borderRadius: '10px', background: '#DCFCE7', color: '#166534', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                        <Clock size={20} />
                      </div>
                      <span style={{ fontSize: '0.84rem', fontWeight: 800, color: '#2F993E', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                        Present Today
                      </span>
                    </div>
                    <span style={{ fontSize: '0.72rem', padding: '4px 10px', borderRadius: '8px', background: '#DCFCE7', color: '#166534', fontWeight: 700 }}>
                      View Punches →
                    </span>
                  </div>

                  <div style={{ fontSize: '2.6rem', fontWeight: 900, color: '#166534', lineHeight: 1 }}>
                    {dashboardOverview?.stats?.present_today ?? employees.length}
                  </div>

                  <div style={{ fontSize: '0.82rem', color: '#68788D', marginTop: '14px', paddingTop: '12px', borderTop: '1px solid #F1F5F9', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                    <span>Biometric Verification</span>
                    <strong style={{ color: '#2F993E' }}>100% Verified</strong>
                  </div>
                </div>
              </div>

              {/* Attendance Snapshot Table Container (Current Day Attendance Only) */}
              <div style={{
                background: 'rgba(255, 255, 255, 0.93)',
                backdropFilter: 'blur(8px)',
                borderRadius: '14px',
                border: '1px solid #D7E3EE',
                boxShadow: '0 2px 10px rgba(16, 38, 61, 0.05)',
                overflow: 'hidden'
              }}>
                {/* Card Header */}
                <div style={{ padding: '18px 24px', borderBottom: '1px solid #F1F5F9', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
                  <div>
                    <h3 style={{ fontSize: '1.1rem', fontWeight: 800, color: '#10263D' }}>
                      Daily Attendance Record
                    </h3>
                    <p style={{ color: '#64748B', fontSize: '0.82rem', marginTop: '2px' }}>
                      {dashboardOverview?.snapshot_date ? new Date(dashboardOverview.snapshot_date).toLocaleDateString('en-US', { weekday: 'long', month: 'short', day: 'numeric', year: 'numeric' }) : new Date().toLocaleDateString('en-US', { weekday: 'long', month: 'short', day: 'numeric', year: 'numeric' })}
                    </p>
                  </div>

                  <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                    {showFullDayAttendance && (
                      <button
                        onClick={() => setShowFullDayAttendance(false)}
                        style={{
                          fontSize: '0.72rem',
                          padding: '4px 8px',
                          borderRadius: '8px',
                          background: '#F1F5F9',
                          border: '1px solid #CBD5E1',
                          color: '#475569',
                          cursor: 'pointer',
                          fontWeight: 700
                        }}
                      >
                        Collapse View
                      </button>
                    )}
                  </div>
                </div>

                {/* Table */}
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '0.86rem' }}>
                    <thead>
                      <tr style={{ background: '#F5F8FC', borderBottom: '1px solid #E2EAF2' }}>
                        <th style={{ padding: '14px 26px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Employee
                        </th>
                        <th style={{ padding: '14px 20px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Department
                        </th>
                        <th style={{ padding: '14px 20px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Status
                        </th>
                        <th style={{ padding: '14px 26px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Punch In
                        </th>
                        <th style={{ padding: '14px 26px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Punch Out
                        </th>
                        <th style={{ padding: '14px 20px', fontSize: '0.72rem', fontWeight: 800, color: '#68788D', textTransform: 'uppercase', letterSpacing: '0.06em' }}>
                          Remarks / Verification
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {dashboardOverview?.recent_attendance && dashboardOverview.recent_attendance.length > 0 ? (
                        dashboardOverview.recent_attendance.map((row) => (
                          <tr
                            key={row.emp_code}
                            onClick={() => {
                              setSelectedEmp(row.emp_code);
                              setActiveTab('attendance');
                            }}
                            style={{
                              borderBottom: '1px solid #F0F4F8',
                              cursor: 'pointer',
                              transition: 'background 0.15s ease'
                            }}
                            onMouseEnter={(e) => { e.currentTarget.style.background = 'rgba(241, 245, 249, 0.75)'; }}
                            onMouseLeave={(e) => { e.currentTarget.style.background = 'transparent'; }}
                          >
                            <td style={{ padding: '14px 26px' }}>
                              <div style={{ fontWeight: 700, color: '#172B45' }}>{row.name}</div>
                              <div style={{ fontSize: '0.76rem', color: '#68788D', marginTop: '1px' }}>
                                <span style={{ fontFamily: 'JetBrains Mono', color: '#0874BD', fontWeight: 700 }}>{row.emp_code}</span>
                                <span style={{ margin: '0 6px', color: '#CBD7E3' }}>•</span>
                                <span>{row.designation}</span>
                              </div>
                            </td>
                            <td style={{ padding: '14px 20px', fontSize: '0.8rem', color: '#68788D' }}>
                              {row.department}
                            </td>
                            <td style={{ padding: '14px 20px' }}>
                              <span style={{
                                display: 'inline-block',
                                padding: '3px 10px',
                                borderRadius: '20px',
                                fontSize: '0.75rem',
                                fontWeight: 700,
                                background: (row.status === 'Present' || row.status === 'Half Day') ? '#EEF9F0' : row.status === 'Leave' ? '#FEF3C7' : (row.status === 'Holiday' || row.status === 'Sunday' || row.status === 'Not Marked') ? '#F1F5F9' : '#FFF1F2',
                                color: (row.status === 'Present' || row.status === 'Half Day') ? '#2F993E' : row.status === 'Leave' ? '#D97706' : (row.status === 'Holiday' || row.status === 'Sunday' || row.status === 'Not Marked') ? '#475569' : '#BE123C',
                                border: `1px solid ${(row.status === 'Present' || row.status === 'Half Day') ? '#C2E8C7' : row.status === 'Leave' ? '#FDE68A' : (row.status === 'Holiday' || row.status === 'Sunday' || row.status === 'Not Marked') ? '#CBD5E1' : '#FECDD3'}`
                              }}>
                                {row.status === 'Leave' ? 'On leave' : row.status}
                              </span>
                            </td>
                            <td style={{ padding: '14px 26px', fontFamily: 'JetBrains Mono', fontSize: '0.84rem', color: '#172B45', fontWeight: 700 }}>
                              {row.punch_in || '—'}
                            </td>
                            <td style={{ padding: '14px 26px', fontFamily: 'JetBrains Mono', fontSize: '0.84rem', color: '#172B45', fontWeight: 700 }}>
                              {row.punch_out || '—'}
                            </td>
                            <td style={{ padding: '14px 20px', fontSize: '0.78rem', color: '#68788D' }}>
                              {row.remarks || 'Standard shift verified'}
                            </td>
                          </tr>
                        ))
                      ) : (
                        employees.map((emp) => (
                          <tr
                            key={emp.emp_code}
                            onClick={() => {
                              setSelectedEmp(emp.emp_code);
                              setActiveTab('attendance');
                            }}
                            style={{
                              borderBottom: '1px solid #F0F4F8',
                              cursor: 'pointer',
                              transition: 'background 0.15s ease'
                            }}
                            onMouseEnter={(e) => { e.currentTarget.style.background = 'rgba(241, 245, 249, 0.75)'; }}
                            onMouseLeave={(e) => { e.currentTarget.style.background = 'transparent'; }}
                          >
                            <td style={{ padding: '14px 26px' }}>
                              <div style={{ fontWeight: 700, color: '#172B45' }}>{emp.name}</div>
                              <div style={{ fontSize: '0.76rem', color: '#68788D', marginTop: '1px' }}>
                                <span style={{ fontFamily: 'JetBrains Mono', color: '#0874BD', fontWeight: 700 }}>{emp.emp_code}</span>
                                <span style={{ margin: '0 6px', color: '#CBD7E3' }}>•</span>
                                <span>{emp.designation}</span>
                              </div>
                            </td>
                            <td style={{ padding: '14px 20px', fontSize: '0.8rem', color: '#68788D' }}>
                              {emp.department}
                            </td>
                            <td style={{ padding: '14px 20px' }}>
                              <span style={{
                                display: 'inline-block',
                                padding: '3px 10px',
                                borderRadius: '20px',
                                fontSize: '0.75rem',
                                fontWeight: 700,
                                background: '#EEF9F0',
                                color: '#2F993E',
                                border: '1px solid #C2E8C7'
                              }}>
                                Present
                              </span>
                            </td>
                            <td style={{ padding: '14px 26px', fontFamily: 'JetBrains Mono', fontSize: '0.84rem', color: '#172B45', fontWeight: 700 }}>
                              08:54
                            </td>
                            <td style={{ padding: '14px 26px', fontFamily: 'JetBrains Mono', fontSize: '0.84rem', color: '#172B45', fontWeight: 700 }}>
                              19:00
                            </td>
                            <td style={{ padding: '14px 20px', fontSize: '0.78rem', color: '#68788D' }}>
                              Standard shift verified
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>

                {/* View Team Attendance Footer Action — toggles inline full table view */}
                <div style={{ padding: '14px 24px', background: '#F8FAFC', borderTop: '1px solid #E2EAF2', textAlign: 'center' }}>
                  <button
                    onClick={() => {
                      setShowFullDayAttendance(!showFullDayAttendance);
                      fetchDashboardOverview();
                    }}
                    style={{
                      background: 'none',
                      border: 'none',
                      color: '#0874BD',
                      fontWeight: 800,
                      fontSize: '0.86rem',
                      cursor: 'pointer',
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: '5px'
                    }}
                  >
                    {showFullDayAttendance ? '✓ Viewing all employees current day attendance' : `View all employees current day attendance (${dashboardOverview?.snapshot_date || 'Today'})`} <ChevronRight size={15} style={{ transform: showFullDayAttendance ? 'rotate(90deg)' : 'none', transition: 'transform 0.2s ease' }} />
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* TAB 0: ALL EMPLOYEES DIRECTORY (CLEAN CARD VIEW FOR IMMEDIATE ACCESS) */}
          {activeTab === 'employees' && (
            <div className="theme-employees">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #F0FDFA 100%)', border: '1px solid #99F6E4' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #0D9488 0%, #0F766E 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(13, 148, 136, 0.3)' }}>
                    <Users size={24} />
                  </div>
                  <div>
                    
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#134E4A', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Company Employees Directory
                    </h2>
                  </div>
                </div>


              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '14px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                  {/* Super Admin Excel Import / Export Toolbar */}
                  {user?.role === 'super_admin' && (
                    <div style={{ display: 'flex', gap: '8px' }}>
                      <label
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          padding: '10px 14px',
                          borderRadius: '8px',
                          background: '#F0FDF4',
                          border: '1px solid #BBF7D0',
                          color: '#166534',
                          fontWeight: 700,
                          fontSize: '0.84rem',
                          cursor: 'pointer',
                          boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                          transition: 'all 0.15s ease'
                        }}
                        title="Upload Excel sheet (.xlsx, .xls) to directly import employee records"
                      >
                        <Upload size={16} /> Import Excel
                        <input
                          type="file"
                          accept=".xlsx, .xls, .csv"
                          onChange={handleImportEmployeesExcel}
                          style={{ display: 'none' }}
                        />
                      </label>

                      <button
                        onClick={handleExportEmployeesExcel}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px',
                          padding: '10px 14px',
                          borderRadius: '8px',
                          background: '#EFF6FF',
                          border: '1px solid #BFDBFE',
                          color: '#1E40AF',
                          fontWeight: 700,
                          fontSize: '0.84rem',
                          cursor: 'pointer',
                          boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
                          transition: 'all 0.15s ease'
                        }}
                        title="Export current employee roster to standard Excel (.xlsx)"
                      >
                        <FileSpreadsheet size={16} /> Export Excel
                      </button>
                    </div>
                  )}

                  {/* Onboard New Employee Button (Super Admin Only) */}
                  {user?.role === 'super_admin' && (
                  <button
                    onClick={async () => {
                      const latestEmps = (await fetchEmployees()) || employees;
                      const maxNum = latestEmps.reduce((max, e) => {
                        const m = /^EMP(\d+)$/i.exec(e.emp_code || '');
                        return m ? Math.max(max, parseInt(m[1], 10)) : max;
                      }, 100);
                      const nextCodeNum = Math.max(latestEmps.length + 101, maxNum + 1);
                      setOnboardingData({
                        emp_code: `EMP${nextCodeNum}`,
                        name: '',
                        department: 'Offset Press & Production',
                        designation: '',
                        date_of_joining: '',
                        base_salary: '',
                        phone: '',
                        email: '',
                        cl_balance: '',
                        dob: '',
                        gender: '',
                        blood_group: '',
                        emergency_phone: '',
                        emergency_relation: '',
                        emergency_contact: '',
                        address: '',
                        pan_number: '',
                        aadhaar_number: '',
                        pf_number: '',
                        uan_number: '',
                        esi_number: '',
                        bank_name: '',
                        account_number: '',
                        ifsc_code: '',
                        branch_name: ''
                      });
                      setOnboardingErrors({});
                      setOnboardingTab('basic');
                      setShowOnboardingModal(true);
                    }}
                    className="btn-indigo-solid"
                    style={{
                      padding: '9px 18px',
                      fontSize: '0.85rem',
                      fontWeight: 800,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '8px'
                    }}
                  >
                    <Plus size={18} /> Onboard New Employee
                  </button>
                  )}

                  <div style={{ position: 'relative', width: '260px' }}>
                    <Search size={16} color="#94A3B8" style={{ position: 'absolute', left: '12px', top: '12px' }} />
                    <input
                      type="text"
                      value={searchEmployeeQuery}
                      onChange={(e) => setSearchEmployeeQuery(e.target.value)}
                      placeholder="Search name, code, dept..."
                      style={{ width: '100%', padding: '9px 12px 9px 36px', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', outline: 'none' }}
                    />
                  </div>
                </div>
              </div>

              {/* Employee Cards Grid - Streamlined, Clickable & Executive */}
              {employees.length === 0 ? (
                <div style={{ padding: '40px', background: '#FFFFFF', borderRadius: '16px', border: '1px solid #E2EAF2', textAlign: 'center', boxShadow: '0 4px 20px rgba(0,0,0,0.03)' }}>
                  <div style={{ width: '56px', height: '56px', borderRadius: '14px', background: '#EEF2FF', color: '#0088FF', display: 'flex', alignItems: 'center', justifyContent: 'center', margin: '0 auto 16px auto' }}>
                    <Users size={28} />
                  </div>
                  <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#0F172A', marginBottom: '12px' }}>Loading Employees...</h3>
                  <button onClick={fetchEmployees} className="btn-indigo-solid" style={{ padding: '10px 22px', fontSize: '0.88rem', fontWeight: 700, cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '8px' }}>
                    <RefreshCw size={16} /> Refresh Roster
                  </button>
                </div>
              ) : (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(320px, 1fr))', gap: '18px' }}>
                {filteredEmployees.map((emp) => {
                  const isSelected = selectedEmp === emp.emp_code;
                  return (
                    <div
                      key={emp.emp_code}
                      onClick={() => {
                        setSelectedEmp(emp.emp_code);
                        setProfileModalEmp(emp);
                        setProfileModalTab('overview');
                        fetchLoans();
                      }}
                      className="lux-card-interactive"
                      style={{
                        padding: '20px 22px',
                        cursor: 'pointer',
                        border: isSelected ? '2px solid #0088FF' : '1px solid rgba(226, 232, 240, 0.85)',
                        background: isSelected ? 'linear-gradient(145deg, #FFFFFF 0%, #F0F7FF 100%)' : '#FFFFFF',
                        borderRadius: '16px',
                        boxShadow: isSelected ? '0 10px 28px rgba(0, 136, 255, 0.18)' : '0 2px 8px rgba(15, 23, 42, 0.04)',
                        display: 'flex',
                        flexDirection: 'column',
                        justifyContent: 'space-between',
                        gap: '16px',
                        position: 'relative',
                        transition: 'all 0.25s cubic-bezier(0.16, 1, 0.3, 1)'
                      }}
                    >
                      {/* Top Row: Avatar, Name, EMP ID, Designation & Status */}
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                          <div style={{
                            width: '46px',
                            height: '46px',
                            borderRadius: '10px',
                            background: isSelected ? '#EBF5FC' : '#F5F8FC',
                            color: isSelected ? '#0874BD' : '#172B45',
                            border: isSelected ? '1.5px solid #93C6EB' : '1px solid #E2EAF2',
                            display: 'flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            fontWeight: 800,
                            fontSize: '1.1rem'
                          }}>
                            {emp.name.charAt(0)}
                          </div>
                          <div>
                            <div style={{ fontSize: '1.02rem', fontWeight: 800, color: '#172B45', lineHeight: 1.25 }}>
                              {emp.name}
                            </div>
                            <div style={{ fontSize: '0.8rem', color: '#68788D', marginTop: '3px' }}>
                              <span style={{ fontWeight: 700, color: '#0874BD', fontFamily: 'JetBrains Mono' }}>{emp.emp_code}</span>
                              <span style={{ margin: '0 6px', color: '#CBD7E3' }}>•</span>
                              <span style={{ fontWeight: 600, color: '#172B45' }}>{emp.designation}</span>
                            </div>
                          </div>
                        </div>

                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                          <span className={`badge ${emp.status === 'Active' ? 'badge-present' : 'badge-inactive'}`}>
                            {emp.status || 'Active'}
                          </span>
                        </div>
                      </div>

                      {/* Department Bar */}
                      <div style={{ display: 'flex', alignItems: 'center', fontSize: '0.78rem', color: '#68788D', padding: '6px 10px', background: '#F5F8FC', borderRadius: '6px', border: '1px solid #E2EAF2' }}>
                        <span>Department: <strong style={{ color: '#172B45' }}>{emp.department}</strong></span>
                      </div>

                      {/* Management Action Buttons: Restricted strictly to Super Admin */}
                      {user?.role === 'super_admin' && (
                      <div style={{
                        paddingTop: '10px',
                        borderTop: '1px solid #F5F8FC',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center'
                      }}>
                        <button
                          onClick={(e) => {
                            e.stopPropagation();
                            setEditingEmp(emp);
                            setEditFormData({ ...emp });
                            setEditEmpErrors({});
                          }}
                          style={{
                            padding: '6px 12px',
                            borderRadius: '6px',
                            background: '#EBF5FC',
                            border: '1px solid #93C6EB',
                            color: '#0874BD',
                            fontSize: '0.78rem',
                            fontWeight: 700,
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            gap: '5px',
                            transition: 'all 0.15s ease'
                          }}
                        >
                          <Edit2 size={13} /> Edit
                        </button>

                        <div style={{ display: 'flex', gap: '6px' }}>
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              handleToggleEmployeeStatus(emp);
                            }}
                            className={emp.status === 'Active' ? 'btn-amber-outline' : 'badge-present'}
                            style={{
                              padding: '6px 10px',
                              borderRadius: '6px',
                              fontSize: '0.75rem',
                              fontWeight: 700,
                              cursor: 'pointer'
                            }}
                          >
                            {emp.status === 'Active' ? 'Deactivate' : 'Activate'}
                          </button>

                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              handleDeleteEmployee(emp);
                            }}
                            className="btn-rose-outline"
                            style={{
                              padding: '6px 10px',
                              borderRadius: '6px',
                              fontSize: '0.75rem',
                              fontWeight: 700,
                              cursor: 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              gap: '4px'
                            }}
                          >
                            <Trash2 size={13} /> Delete
                          </button>
                        </div>
                      </div>
                      )}
                    </div>
                  );
                })}
              </div>
              )}
            </div>
          )}

          {/* TAB 1: ATTENDANCE & PUNCH REGISTER WITH INTEGRATED BIOMETRIC & HOLIDAY CALENDAR */}
          {activeTab === 'attendance' && (user?.role === 'super_admin' || hasPerm('attendance_tracking') || hasPerm('breaks_lunch_tracking')) && (
            <div className="theme-attendance">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #F0F9FF 100%)', border: '1px solid #BAE6FD' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #0284C7 0%, #0369A1 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(2, 132, 199, 0.3)' }}>
                    <Clock size={24} />
                  </div>
                  <div>
                    
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#0C4A6E', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Biometric Attendance Register
                    </h2>
                  </div>
                </div>
                <div>
                  <span style={{ fontSize: '0.8rem', padding: '5px 12px', borderRadius: '8px', background: '#F1F5F9', color: '#334155', fontWeight: 700 }}>
                    Month: {selectedMonth}
                  </span>
                </div>
              </div>
              {!selectedEmp ? (
                <div style={{
                  padding: '48px 32px',
                  background: '#FFFFFF',
                  borderRadius: '16px',
                  border: '1.5px dashed #CBD7E3',
                  textAlign: 'center',
                  boxShadow: 'var(--shadow-sm)',
                  margin: '10px 0 24px 0'
                }}>
                  <div style={{ width: '56px', height: '56px', borderRadius: '14px', background: '#EBF5FC', color: '#0874BD', display: 'flex', alignItems: 'center', justifyContent: 'center', margin: '0 auto 16px auto' }}>
                    <Users size={28} />
                  </div>
                  <h3 style={{ fontSize: '1.2rem', fontWeight: 800, color: '#172B45', marginBottom: '14px' }}>
                    Select an employee to view attendance
                  </h3>
                  <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap' }}>
                    {employees.slice(0, 5).map(e => (
                      <button
                        key={e.emp_code}
                        onClick={() => setSelectedEmp(e.emp_code)}
                        style={{
                          padding: '7px 14px',
                          borderRadius: '8px',
                          background: '#F5F8FC',
                          border: '1px solid #CBD7E3',
                          color: '#0874BD',
                          fontSize: '0.82rem',
                          fontWeight: 700,
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px'
                        }}
                      >
                        <UserCheck size={14} /> {e.name} ({e.emp_code})
                      </button>
                    ))}
                  </div>
                </div>
              ) : (
                <>
                  {/* Employee Summary Card */}
                  {attendanceData && (
                <div className="glass-panel" style={{ padding: '20px 24px', marginBottom: '24px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '20px' }}>
                  <div>
                    <div style={{ color: '#64748B', fontSize: '0.75rem', fontWeight: 700 }}>EMPLOYEE NAME</div>
                    <div style={{ fontSize: '1.25rem', fontWeight: 800, color: '#1E40AF', marginTop: '2px' }}>
                      {attendanceData.employee.name}
                    </div>
                    <div style={{ color: '#64748B', fontSize: '0.8rem' }}>{attendanceData.employee.emp_code} • {attendanceData.employee.designation}</div>
                  </div>

                  {(user?.role === 'super_admin' || hasPerm('pf_esi_calculating') || hasPerm('monthly_deductions_payroll')) && (
                    <div>
                      <div style={{ color: '#64748B', fontSize: '0.75rem', fontWeight: 700 }}>BASE SALARY (FIXED)</div>
                      <div style={{ fontSize: '1.25rem', fontWeight: 800, color: '#0F172A', marginTop: '2px' }}>
                        ₹{attendanceData.employee.base_salary?.toLocaleString('en-IN')}
                      </div>
                      <div style={{ color: '#64748B', fontSize: '0.8rem' }}>Gross Base Per Month</div>
                    </div>
                  )}

                  {(user?.role === 'super_admin' || hasPerm('leave_cl_balance')) && (
                    <div>
                      <div style={{ color: '#64748B', fontSize: '0.75rem', fontWeight: 700 }}>CASUAL LEAVE (CL) BALANCE</div>
                      <div style={{ fontSize: '1.25rem', fontWeight: 800, color: '#D97706', marginTop: '2px' }}>
                        {attendanceData.summary?.cl_balance ?? attendanceData.employee?.cl_balance ?? 12} Days Available
                      </div>
                      <div style={{ color: '#64748B', fontSize: '0.8rem' }}>Annual Allotment: 12 Days</div>
                    </div>
                  )}

                  {(user?.role === 'super_admin' || hasPerm('breaks_lunch_tracking')) && (
                    <div>
                      <div style={{ color: '#64748B', fontSize: '0.75rem', fontWeight: 700 }}>OVERTIME & SHORT DUTY</div>
                      <div style={{ fontSize: '1.25rem', fontWeight: 800, color: '#0284C7', marginTop: '2px' }}>
                        +{attendanceData.summary?.total_ot_hours || 0}h / -{attendanceData.summary?.total_less_duty_hours || 0}h
                      </div>
                      <div style={{ color: '#047857', fontSize: '0.8rem', fontWeight: 700 }}>
                        Balance OT: {attendanceData.summary?.balance_ot_hours || 0} Hrs
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* Standardized Single View Switcher Selector */}
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', flexWrap: 'wrap', gap: '14px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', background: '#FFFFFF', border: '1.5px solid #CBD5E1', borderRadius: '10px', padding: '5px 12px', boxShadow: '0 1px 3px rgba(0,0,0,0.04)' }}>
                    <span style={{ fontSize: '0.75rem', fontWeight: 700, color: '#64748B', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                      Display Format:
                    </span>
                    <select
                      value={calendarViewMode}
                      onChange={(e) => setCalendarViewMode(e.target.value)}
                      style={{
                        padding: '6px 12px',
                        borderRadius: '6px',
                        border: '1px solid #CBD5E1',
                        background: '#F8FAFC',
                        color: '#0066CC',
                        fontWeight: 800,
                        fontSize: '0.85rem',
                        cursor: 'pointer',
                        outline: 'none'
                      }}
                    >
                      <option value="table">📋 Biometric Register Table</option>
                      <option value="calendar">📅 Calendar & Holidays Matrix</option>
                    </select>

                    {/* Quick Month Switcher for Calendar & Punch History */}
                    <div style={{ display: 'inline-flex', alignItems: 'center', background: '#FFFFFF', padding: '3px 8px', borderRadius: '8px', border: '1.5px solid #BAE6FD', gap: '6px' }}>
                      <button
                        onClick={() => {
                          const [y, m] = selectedMonth.split('-').map(Number);
                          const prevDate = new Date(y, m - 2, 1);
                          setSelectedMonth(`${prevDate.getFullYear()}-${String(prevDate.getMonth() + 1).padStart(2, '0')}`);
                        }}
                        title="View Previous Month Attendance & Punches"
                        style={{ padding: '4px 8px', background: '#F0F9FF', border: '1px solid #BAE6FD', borderRadius: '5px', color: '#0284C7', fontWeight: 800, fontSize: '0.75rem', cursor: 'pointer' }}
                      >
                        ◀ Prev Month
                      </button>
                      <span style={{ padding: '0 6px', fontSize: '0.82rem', fontWeight: 800, color: '#0C4A6E', fontFamily: 'JetBrains Mono' }}>
                        {selectedMonth}
                      </span>
                      <button
                        onClick={() => {
                          const [y, m] = selectedMonth.split('-').map(Number);
                          const nextDate = new Date(y, m, 1);
                          setSelectedMonth(`${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}`);
                        }}
                        title="View Next Month Attendance & Punches"
                        style={{ padding: '4px 8px', background: '#F0F9FF', border: '1px solid #BAE6FD', borderRadius: '5px', color: '#0284C7', fontWeight: 800, fontSize: '0.75rem', cursor: 'pointer' }}
                      >
                        Next Month ▶
                      </button>
                    </div>
                  </div>


                </div>

                {/* Holiday Calendar Action for Super Admin */}
                {user?.role === 'super_admin' && (
                  <button
                    onClick={() => {
                      setHolidayErrors({});
                      setHolidayModal(true);
                    }}
                    className="btn-indigo-solid"
                    style={{
                      padding: '8px 14px',
                      fontSize: '0.82rem',
                      fontWeight: 700,
                      cursor: 'pointer',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px'
                    }}
                  >
                    <Calendar size={15} /> + Add Company Holiday
                  </button>
                )}
              </div>

              {/* CALENDAR VIEW MODE */}
              {calendarViewMode === 'calendar' && (
                <div className="glass-panel" style={{ padding: '24px', marginBottom: '24px' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '10px' }}>
                    <div>
                      <h3 style={{ fontSize: '1.1rem', fontWeight: 800, color: '#0F172A', display: 'flex', alignItems: 'center', gap: '8px' }}>
                        <Calendar size={18} color="#1E40AF" />
                        Attendance & Leave Calendar ({selectedMonth})
                      </h3>
                    </div>

                    {/* Distinct Color Legend */}
                    <div style={{ display: 'flex', gap: '10px', fontSize: '0.72rem', fontWeight: 800, flexWrap: 'wrap', background: '#F8FAFC', padding: '6px 14px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ display: 'flex', alignItems: 'center', gap: '5px', color: '#15803D' }}>
                        <span style={{ width: '10px', height: '10px', borderRadius: '3px', background: '#22C55E', boxShadow: '0 0 4px #22C55E' }}></span> Present (Duty)
                      </span>
                      <span style={{ display: 'flex', alignItems: 'center', gap: '5px', color: '#1E40AF' }}>
                        <span style={{ width: '10px', height: '10px', borderRadius: '3px', background: '#3B82F6', boxShadow: '0 0 4px #3B82F6' }}></span> Govt. / Gazetted Holiday
                      </span>
                      <span style={{ display: 'flex', alignItems: 'center', gap: '5px', color: '#64748B' }}>
                        <span style={{ width: '10px', height: '10px', borderRadius: '3px', background: '#94A3B8' }}></span> Sunday (Weekly Off)
                      </span>
                      <span style={{ display: 'flex', alignItems: 'center', gap: '5px', color: '#B45309' }}>
                        <span style={{ width: '10px', height: '10px', borderRadius: '3px', background: '#F59E0B', boxShadow: '0 0 4px #F59E0B' }}></span> Approved Paid CL (Casual Leave)
                      </span>
                      <span style={{ display: 'flex', alignItems: 'center', gap: '5px', color: '#DC2626' }}>
                        <span style={{ width: '10px', height: '10px', borderRadius: '3px', background: '#EF4444', boxShadow: '0 0 4px #EF4444' }}></span> Unapproved Absent / LOP (Loss of Pay)
                      </span>
                    </div>
                  </div>

                  {/* 7-Column Day Headers */}
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: '8px', marginBottom: '8px', textAlign: 'center', fontWeight: 800, fontSize: '0.78rem', color: '#475569' }}>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Sun</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Mon</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Tue</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Wed</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Thu</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Fri</div>
                    <div style={{ padding: '6px', background: '#F8FAFC', borderRadius: '6px' }}>Sat</div>
                  </div>

                  {/* Calendar Day Tiles */}
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: '8px' }}>
                    {/* Dynamic padding cells based on starting day of the selected month */}
                    {Array.from({ length: new Date(selectedMonth + '-01').getDay() }).map((_, idx) => (
                      <div key={'empty-' + idx} style={{ minHeight: '100px', background: '#F8FAFC', borderRadius: '10px', border: '1px dashed #E2E8F0', opacity: 0.4 }}></div>
                    ))}

                    {attendanceData?.records.map((r) => {
                      const dayNumber = r.date.split('-')[2];
                      const holidayInfo = holidaysList.find(h => h.date === r.date);
                      const isHoliday = r.status === 'Holiday' || !!holidayInfo;
                      const isSunday = r.status === 'Sunday' || r.day_name === 'Sunday';
                      const isLeave = r.status === 'Leave';
                      const isAbsent = r.status === 'Absent';
                      const isPresent = r.status === 'Present';

                      let tileBg = '#F0FDF4';
                      let tileBorder = '#86EFAC';
                      let statusBadgeBg = '#DCFCE7';
                      let statusBadgeColor = '#15803D';
                      let statusText = 'PRESENT';

                      if (isHoliday) {
                        // Govt. / Gazetted Holiday: Soft Sky Blue with bold sapphire border
                        tileBg = '#EFF6FF';
                        tileBorder = '#60A5FA';
                        statusBadgeBg = '#DBEAFE';
                        statusBadgeColor = '#1D4ED8';
                        statusText = 'GOVT. HOLIDAY';
                      } else if (isSunday) {
                        // Weekly Off / Sunday: Muted Slate
                        tileBg = '#F8FAFC';
                        tileBorder = '#CBD5E1';
                        statusBadgeBg = '#E2E8F0';
                        statusBadgeColor = '#475569';
                        statusText = 'WEEKLY OFF';
                      } else if (isLeave) {
                        // Approved Casual Leave (CL): Warm Amber
                        tileBg = '#FFFBEB';
                        tileBorder = '#FBBF24';
                        statusBadgeBg = '#FEF3C7';
                        statusBadgeColor = '#B45309';
                        statusText = 'CASUAL LEAVE (CL)';
                      } else if (isAbsent) {
                        // Absent / Loss of Pay (LOP): High-alert Coral Red
                        tileBg = '#FEF2F2';
                        tileBorder = '#F87171';
                        statusBadgeBg = '#FEE2E2';
                        statusBadgeColor = '#B91C1C';
                        statusText = 'ABSENT (LOP)';
                      }

                      const canEditAttendance = hasPerm('attendance_tracking') || hasPerm('breaks_lunch_tracking');

                      return (
                        <div
                          key={r.date}
                          onClick={() => {
                            if (canEditAttendance) {
                              setAttendanceRemarksError('');
                              setAttendanceAdjustmentModal({
                                ...r,
                                emp_code: attendanceData.employee.emp_code,
                                emp_name: attendanceData.employee.name
                              });
                            }
                          }}
                          style={{
                            minHeight: '104px',
                            background: tileBg,
                            border: `1.5px solid ${tileBorder}`,
                            borderRadius: '10px',
                            padding: '10px',
                            display: 'flex',
                            flexDirection: 'column',
                            justifyContent: 'space-between',
                            cursor: canEditAttendance ? 'pointer' : 'default',
                            transition: 'all 0.18s ease',
                            boxShadow: '0 1px 2px rgba(0,0,0,0.03)'
                          }}
                          onMouseEnter={(e) => {
                            if (canEditAttendance) {
                              e.currentTarget.style.transform = 'translateY(-2px)';
                              e.currentTarget.style.boxShadow = '0 4px 12px rgba(0,0,0,0.08)';
                            }
                          }}
                          onMouseLeave={(e) => {
                            if (canEditAttendance) {
                              e.currentTarget.style.transform = 'translateY(0)';
                              e.currentTarget.style.boxShadow = '0 1px 2px rgba(0,0,0,0.03)';
                            }
                          }}
                        >
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                            <span style={{ fontSize: '0.95rem', fontWeight: 800, color: isSunday ? '#64748B' : (isHoliday ? '#1E40AF' : '#0F172A'), fontFamily: 'JetBrains Mono' }}>
                              {dayNumber}
                            </span>
                            <span style={{ fontSize: '0.65rem', fontWeight: 800, padding: '2px 6px', borderRadius: '4px', background: statusBadgeBg, color: statusBadgeColor }}>
                              {statusText}
                            </span>
                          </div>

                          <div style={{ marginTop: '4px', fontSize: '0.72rem', color: '#334155' }}>
                            {isPresent && (
                              <div>
                                <div style={{ color: '#047857', fontWeight: 700, fontFamily: 'JetBrains Mono' }}>
                                  In: {r.in_time ? r.in_time.split(' ')[0] : '09:00'}
                                </div>
                                <div style={{ color: '#1E40AF', fontWeight: 600, fontFamily: 'JetBrains Mono' }}>
                                  Out: {r.out_time ? r.out_time.split(' ')[0] : '19:00'}
                                </div>
                                {r.ot_hours > 0 && <span style={{ color: '#059669', fontWeight: 700 }}>+{r.ot_hours}h OT</span>}
                                {r.less_duty_hours > 0 && <span style={{ color: '#DC2626', fontWeight: 700 }}>-{r.less_duty_hours}h Short</span>}
                              </div>
                            )}

                            {isHoliday && (
                              <div style={{ fontWeight: 700, color: '#1E40AF', lineHeight: 1.2 }}>
                                {holidayInfo?.title || r.remarks || 'Gazetted Holiday'}
                              </div>
                            )}

                            {isSunday && (
                              <div style={{ color: '#94A3B8', fontWeight: 600 }}>Weekly Off</div>
                            )}

                            {isLeave && (
                              <div style={{ color: '#B45309', fontWeight: 700 }}>{r.remarks || 'Approved CL'}</div>
                            )}

                            {isAbsent && (
                              <div style={{ color: '#B91C1C', fontWeight: 700 }}>Loss of Pay (LOP)</div>
                            )}
                          </div>

                          {canEditAttendance && (
                            <div style={{ fontSize: '0.65rem', color: '#94A3B8', textAlign: 'right', marginTop: '4px' }}>
                              Edit ✎
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Attendance Table Card (Matches image layout) */}
              {calendarViewMode === 'table' && (
                <div className="glass-panel" style={{ overflow: 'hidden' }}>
                  <div style={{ padding: '18px 24px', borderBottom: '1px solid #E2E8F0', display: 'flex', alignItems: 'center', justifyContent: 'space-between', background: '#F8FAFC' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                      <Clock size={20} color="#1E40AF" />
                      <h3 style={{ fontSize: '1.05rem', fontWeight: 700, color: '#0F172A' }}>
                        Monthly Biometric Punch Register for {attendanceData?.employee.name} ({selectedMonth})
                      </h3>
                    </div>
                    <span style={{ fontSize: '0.75rem', color: '#475569', background: '#FFFFFF', padding: '4px 10px', borderRadius: '6px', border: '1px solid #CBD5E1', fontWeight: 600 }}>
                      Normal Shift: 9:00 AM - 7:00 PM (Lunch: 2:00 PM - 2:30 PM)
                    </span>
                  </div>

                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '0.82rem' }}>
                      <thead>
                        <tr style={{ background: '#F1F5F9', color: '#475569', borderBottom: '1px solid #CBD5E1', textTransform: 'uppercase', fontSize: '0.72rem', letterSpacing: '0.05em' }}>
                          <th style={{ padding: '12px 14px' }}>Day</th>
                          <th style={{ padding: '12px 14px' }}>Date</th>
                          <th style={{ padding: '12px 14px' }}>Punch In</th>
                          <th style={{ padding: '12px 14px' }}>Lunch Out</th>
                          <th style={{ padding: '12px 14px' }}>Lunch In</th>
                          <th style={{ padding: '12px 14px' }}>Punch Out</th>
                          <th style={{ padding: '12px 14px' }}>Lunch Duration</th>
                          <th style={{ padding: '12px 14px' }}>Norm Hrs</th>
                          <th style={{ padding: '12px 14px' }}>OT Hours</th>
                          <th style={{ padding: '12px 14px' }}>Less Duty</th>
                          <th style={{ padding: '12px 14px' }}>Status</th>
                          <th style={{ padding: '12px 14px' }}>Remarks / Biometric Event</th>
                          {(hasPerm('attendance_tracking') || hasPerm('breaks_lunch_tracking')) && (
                            <th style={{ padding: '12px 14px', textAlign: 'center' }}>Action</th>
                          )}
                        </tr>
                      </thead>
                      <tbody>
                        {attendanceData?.records.map((r) => {
                          let badgeClass = 'badge-present';
                          if (r.status === 'Holiday') badgeClass = 'badge-holiday';
                          if (r.status === 'Sunday') badgeClass = 'badge-sunday';
                          if (r.status === 'Leave') badgeClass = 'badge-leave';
                          if (r.status === 'Absent') badgeClass = 'badge-absent';
                          if (r.status === 'Half Day') badgeClass = 'badge-halfday';

                          const canEdit = hasPerm('attendance_tracking') || hasPerm('breaks_lunch_tracking');

                          return (
                            <tr
                              key={r.date}
                              style={{
                                borderBottom: '1px solid #F1F5F9',
                                background: r.status === 'Sunday' ? '#F8FAFC' : (r.status === 'Holiday' ? '#EFF6FF' : '#FFFFFF')
                              }}
                            >
                              <td style={{ padding: '11px 14px', fontWeight: 700, color: '#1E293B' }}>{r.day_name}</td>
                              <td style={{ padding: '11px 14px', fontFamily: 'JetBrains Mono', color: '#475569', fontWeight: 600 }}>{r.date}</td>
                              <td style={{ padding: '11px 14px', color: r.in_time ? '#047857' : '#94A3B8', fontWeight: 700, fontFamily: 'JetBrains Mono' }}>
                                {r.in_time || '-'}
                              </td>
                              <td style={{ padding: '11px 14px', fontFamily: 'JetBrains Mono', color: r.lunch_out ? '#B45309' : '#94A3B8', fontWeight: 600 }}>
                                {r.lunch_out || '-'}
                              </td>
                              <td style={{ padding: '11px 14px', fontFamily: 'JetBrains Mono', color: r.lunch_in ? '#0284C7' : '#94A3B8', fontWeight: 600 }}>
                                {r.lunch_in || '-'}
                              </td>
                              <td style={{ padding: '11px 14px', fontFamily: 'JetBrains Mono', color: r.out_time ? '#6D28D9' : '#94A3B8', fontWeight: 700 }}>
                                {r.out_time || '-'}
                              </td>
                              <td style={{ padding: '11px 14px', color: r.lunch_duration_mins > 35 ? '#BE123C' : '#475569', fontWeight: r.lunch_duration_mins > 35 ? 700 : 500 }}>
                                {r.lunch_duration_mins ? `${r.lunch_duration_mins} mins` : '-'}
                              </td>
                              <td style={{ padding: '11px 14px', color: '#334155', fontWeight: 600 }}>{r.normal_duty_hrs ? `${r.normal_duty_hrs}:00` : '-'}</td>
                              <td style={{ padding: '11px 14px', color: r.ot_hours > 0 ? '#047857' : '#94A3B8', fontWeight: r.ot_hours > 0 ? 800 : 400 }}>
                                {r.ot_hours > 0 ? `+${r.ot_hours}h` : '-'}
                              </td>
                              <td style={{ padding: '11px 14px', color: r.less_duty_hours > 0 ? '#BE123C' : '#94A3B8', fontWeight: r.less_duty_hours > 0 ? 800 : 400 }}>
                                {r.less_duty_hours > 0 ? `-${r.less_duty_hours}h` : '-'}
                              </td>
                              <td style={{ padding: '11px 14px' }}>
                                <span className={`badge ${badgeClass}`}>{r.status}</span>
                              </td>
                              <td style={{ padding: '11px 14px', color: '#475569', fontSize: '0.8rem', fontWeight: 500 }}>{r.remarks || ''}</td>
                              {canEdit && (
                                <td style={{ padding: '11px 14px', textAlign: 'center' }}>
                                  <button
                                    onClick={() => {
                                      setAttendanceRemarksError('');
                                      setAttendanceAdjustmentModal({
                                        ...r,
                                        emp_code: attendanceData.employee.emp_code,
                                        emp_name: attendanceData.employee.name
                                      });
                                    }}
                                    style={{
                                      padding: '4px 8px',
                                      borderRadius: '6px',
                                      background: '#EFF6FF',
                                      border: '1px solid #BFDBFE',
                                      color: '#1E40AF',
                                      fontSize: '0.75rem',
                                      fontWeight: 600,
                                      cursor: 'pointer'
                                    }}
                                  >
                                    Adjust
                                  </button>
                                </td>
                              )}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {/* Footer Metrics */}
                  {attendanceData && (
                    <div style={{ padding: '18px 24px', background: '#F8FAFC', borderTop: '1px solid #E2E8F0', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '14px' }}>
                      <div style={{ display: 'flex', gap: '18px', fontSize: '0.82rem', color: '#475569' }}>
                        <span>Present: <strong style={{ color: '#047857' }}>{attendanceData.summary.present_days} Days</strong></span>
                        <span>Holidays: <strong style={{ color: '#1D4ED8' }}>{attendanceData.summary.holiday_days}</strong></span>
                        <span>Leaves: <strong style={{ color: '#B45309' }}>{attendanceData.summary.leave_days}</strong></span>
                        <span>Absent: <strong style={{ color: '#BE123C' }}>{attendanceData.summary.absent_days}</strong></span>
                      </div>

                      <div style={{ display: 'flex', gap: '16px', fontSize: '0.85rem' }}>
                        <span style={{ color: '#475569' }}>Total OT Hours: <strong style={{ color: '#047857' }}>{attendanceData.summary.total_ot_hours} Hrs</strong></span>
                        <span style={{ color: '#475569' }}>Total Less Duty: <strong style={{ color: '#BE123C' }}>{attendanceData.summary.total_less_duty_hours} Hrs</strong></span>
                        <span style={{ color: '#475569' }}>Balance OT Hours: <strong style={{ color: '#0284C7' }}>{attendanceData.summary.balance_ot_hours} Hrs</strong></span>
                      </div>
                    </div>
                  )}
                </div>
              )}
                </>
              )}
            </div>
          )}

          {/* TAB 2: BIOMETRIC TERMINAL CONNECTION & SYNC (SUPER ADMIN ONLY) */}
          {activeTab === 'biometric' && user?.role === 'super_admin' && (
            <div className="theme-biometric">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #F5F3FF 100%)', border: '1px solid #DDD6FE' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #8B5CF6 0%, #6D28D9 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(139, 92, 246, 0.3)' }}>
                    <Cpu size={24} />
                  </div>
                  <div>
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#4C1D95', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Biometric Machines & Sync
                    </h2>
                  </div>
                </div>
              </div>
              <div className="glass-panel" style={{ width: '100%', padding: '28px' }}>
                {/* Header */}
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', borderBottom: '1px solid #E2E8F0', paddingBottom: '16px', marginBottom: '22px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                    <div style={{ width: '44px', height: '44px', borderRadius: '12px', background: '#EFF6FF', border: '1px solid #DBEAFE', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                      <Cpu size={24} color="#2563EB" />
                    </div>
                    <div>
                      <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#0F172A' }}>Biometric Hardware Connection</h3>
                    </div>
                  </div>
                  <span className="badge badge-present" style={{ fontSize: '0.78rem', padding: '5px 12px' }}>
                    Connected
                  </span>
                </div>

                {/* Connection Architecture Grid */}
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '16px', marginBottom: '22px' }}>
                  <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '12px', border: '1px solid #E2E8F0' }}>
                    <span style={{ fontSize: '0.72rem', color: '#64748B', display: 'block', fontWeight: 700, textTransform: 'uppercase' }}>Terminal Model</span>
                    <strong style={{ fontSize: '0.95rem', color: '#0F172A', display: 'block', marginTop: '4px' }}>eSSL BioFace K30</strong>
                  </div>

                  <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '12px', border: '1px solid #E2E8F0' }}>
                    <span style={{ fontSize: '0.72rem', color: '#64748B', display: 'block', fontWeight: 700, textTransform: 'uppercase' }}>IP Address & Port</span>
                    <strong style={{ fontSize: '1.05rem', color: '#2563EB', fontFamily: 'JetBrains Mono', display: 'block', marginTop: '4px' }}>192.168.1.201 : 4370</strong>
                  </div>

                  <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '12px', border: '1px solid #E2E8F0' }}>
                    <span style={{ fontSize: '0.72rem', color: '#64748B', display: 'block', fontWeight: 700, textTransform: 'uppercase' }}>Protocol</span>
                    <strong style={{ fontSize: '0.95rem', color: '#0F172A', display: 'block', marginTop: '4px' }}>TCP/IP</strong>
                  </div>
                </div>

                {/* Single Primary Action Button */}
                <button
                  onClick={handleSyncBiometric}
                  disabled={isSyncingBiometric}
                  className="btn-indigo-solid"
                  style={{
                    width: '100%',
                    padding: '13px',
                    fontSize: '0.95rem',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    gap: '10px'
                  }}
                >
                  <RefreshCw size={18} className={isSyncingBiometric ? 'animate-spin' : ''} />
                  {isSyncingBiometric ? 'Syncing Punches...' : 'Sync Biometric Punches'}
                </button>

                {syncStatusMsg && (
                  <div style={{ marginTop: '16px', padding: '12px', background: '#ECFDF5', border: '1px solid #A7F3D0', borderRadius: '8px', fontSize: '0.85rem', color: '#047857', textAlign: 'center', fontWeight: 700 }}>
                    ✓ {syncStatusMsg}
                  </div>
                )}
              </div>
            </div>
          )}

          {/* TAB 3: LOANS, ADVANCES & MONTHLY DEDUCTION ALLOCATION */}
          {activeTab === 'loans' && hasPerm('loans_advances') && (
            <div className="theme-loans">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #FFFBEB 100%)', border: '1px solid #FDE68A' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #D97706 0%, #B45309 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(217, 119, 6, 0.3)' }}>
                    <BadgeDollarSign size={24} />
                  </div>
                  <div>
                    
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#78350F', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Loans & Salary Advance Manager
                    </h2>
                  </div>
                </div>
                <div>
                  
                </div>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(340px, 1fr))', gap: '24px', marginBottom: '24px' }}>
                {/* Issue Loan Form */}
                <div className="glass-panel" style={{ padding: '24px' }}>
                  <h3 style={{ fontSize: '1.1rem', fontWeight: 700, color: '#0F172A', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <DollarSign size={20} color="#2563EB" /> Issue Loan / Salary Advance
                  </h3>

                  <form
                    onSubmit={async (e) => {
                      e.preventDefault();
                      try {
                        const res = await fetch(`${API_BASE}/loans`, {
                          method: 'POST',
                          headers: {
                            'Content-Type': 'application/json',
                            Authorization: `Bearer ${token}`
                          },
                          body: JSON.stringify(newLoan)
                        });
                        if (res.ok) {
                          triggerNotify('Loan / Advance issued successfully with scheduled monthly deductions');
                          fetchLoans();
                          fetchPayrollPreview();
                        }
                      } catch (err) {
                        console.error(err);
                      }
                    }}
                    style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}
                  >
                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Employee</label>
                      <select
                        value={newLoan.emp_code}
                        onChange={(e) => setNewLoan({ ...newLoan, emp_code: e.target.value })}
                        style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem' }}
                      >
                        {employees.map(emp => (
                          <option key={emp.emp_code} value={emp.emp_code}>{emp.emp_code} - {emp.name}</option>
                        ))}
                      </select>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Total Loan Amount (₹)</label>
                        <input
                          type="number"
                          value={newLoan.total_amount}
                          onChange={(e) => {
                            const amt = +e.target.value || 0;
                            const tenure = newLoan.tenure_months || 1;
                            const monthly = tenure > 0 ? Math.round(amt / tenure) : amt;
                            setNewLoan({
                              ...newLoan,
                              total_amount: amt,
                              monthly_deduction: monthly
                            });
                          }}
                          style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem', fontWeight: 700 }}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Tenure (Repayment Months)</label>
                        <input
                          type="number"
                          min="1"
                          max="60"
                          value={newLoan.tenure_months}
                          onChange={(e) => {
                            const tenure = +e.target.value || 1;
                            const amt = newLoan.total_amount || 0;
                            const monthly = tenure > 0 ? Math.round(amt / tenure) : amt;
                            setNewLoan({
                              ...newLoan,
                              tenure_months: tenure,
                              monthly_deduction: monthly
                            });
                          }}
                          style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem', fontWeight: 700 }}
                        />
                      </div>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                          Monthly Deduction (₹ / Month)
                        </label>
                        <input
                          type="number"
                          value={newLoan.monthly_deduction}
                          onChange={(e) => {
                            const monthly = +e.target.value || 1;
                            const amt = newLoan.total_amount || 0;
                            const tenure = monthly > 0 ? Math.ceil(amt / monthly) : 1;
                            setNewLoan({
                              ...newLoan,
                              monthly_deduction: monthly,
                              tenure_months: tenure
                            });
                          }}
                          style={{ width: '100%', padding: '10px', background: '#EFF6FF', border: '1.5px solid #93C5FD', borderRadius: '8px', color: '#1E40AF', fontSize: '0.9rem', fontWeight: 800 }}
                        />
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Deduction Start Month</label>
                        <input
                          type="month"
                          value={newLoan.start_month}
                          onChange={(e) => setNewLoan({ ...newLoan, start_month: e.target.value })}
                          style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem' }}
                        />
                      </div>
                    </div>

                    {/* Live Calculation Callout */}
                    <div style={{ padding: '10px 14px', background: '#F8FAFC', borderRadius: '8px', border: '1px solid #E2E8F0', fontSize: '0.8rem', color: '#334155', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                      <span>Repayment Schedule:</span>
                      <strong style={{ color: '#2563EB' }}>
                        ₹{newLoan.monthly_deduction?.toLocaleString('en-IN')}/mo for {newLoan.tenure_months} Months
                      </strong>
                    </div>

                    <button
                      type="submit"
                      className="btn-indigo-solid"
                      style={{
                        marginTop: '4px',
                        padding: '12px',
                        fontSize: '0.9rem',
                        cursor: 'pointer'
                      }}
                    >
                      Grant Loan & Save Deduction Schedule
                    </button>
                  </form>
                </div>

                {/* Selected Employee Loan & Amortization Summary */}
                <div className="glass-panel" style={{ padding: '24px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '16px' }}>
                    <h3 style={{ fontSize: '1.05rem', fontWeight: 700, color: '#0F172A' }}>
                      Loan Ledger: {employees.find(e => e.emp_code === newLoan.emp_code)?.name || newLoan.emp_code}
                    </h3>
                  </div>

                  {loansList.filter(l => l.emp_code === newLoan.emp_code).length === 0 ? (
                    <div style={{ padding: '24px', background: '#F8FAFC', borderRadius: '10px', border: '1px dashed #CBD5E1', textAlign: 'center', color: '#64748B', fontSize: '0.85rem' }}>
                      No active loans or advances for this employee.
                    </div>
                  ) : (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                      {loansList.filter(l => l.emp_code === newLoan.emp_code).map(loan => (
                        <div key={loan.id} style={{ background: '#F8FAFC', border: '1px solid #E2E8F0', padding: '14px 18px', borderRadius: '10px' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                            <div>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                                <strong style={{ color: '#0F172A', fontSize: '0.95rem' }}>{loan.loan_type}</strong>
                                <span className={loan.status === 'Active' ? 'badge badge-present' : 'badge badge-sunday'}>{loan.status}</span>
                              </div>
                              <span style={{ fontSize: '0.72rem', color: '#64748B', display: 'block', marginTop: '2px' }}>Deduction Starts: {loan.start_month} ({loan.tenure_months} Months)</span>
                              {loan.status === 'Closed' && (
                                <span style={{ fontSize: '0.74rem', color: '#059669', fontWeight: 700, display: 'block', marginTop: '3px' }}>
                                  ✓ Loan Cleared — Salary Deduction Halted
                                </span>
                              )}
                            </div>
                            {loan.status === 'Active' && hasPerm('loans_advances') && (
                              <button
                                onClick={() => handleClearLoan(loan)}
                                className="btn-indigo-solid"
                                style={{
                                  padding: '5px 12px',
                                  fontSize: '0.76rem',
                                  cursor: 'pointer'
                                }}
                              >
                                Clear Full Loan
                              </button>
                            )}
                          </div>

                          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '8px', fontSize: '0.78rem', borderTop: '1px solid #E2E8F0', paddingTop: '8px' }}>
                            <div>
                              <span style={{ color: '#64748B', display: 'block' }}>Original Loan</span>
                              <strong style={{ color: '#0F172A' }}>₹{loan.total_amount?.toLocaleString('en-IN')}</strong>
                            </div>
                            <div>
                              <span style={{ color: '#64748B', display: 'block' }}>Monthly Cut</span>
                              <strong style={{ color: loan.status === 'Active' ? '#BE123C' : '#64748B' }}>
                                {loan.status === 'Active' ? `₹${loan.monthly_deduction?.toLocaleString('en-IN')}/mo` : '₹0 (Stopped)'}
                              </strong>
                            </div>
                            <div>
                              <span style={{ color: '#64748B', display: 'block' }}>Current Balance</span>
                              <strong style={{ color: loan.status === 'Active' ? '#D97706' : '#059669' }}>
                                ₹{loan.remaining_balance?.toLocaleString('en-IN')}
                              </strong>
                            </div>
                          </div>
                        </div>
                      ))}

                      <div style={{ background: '#ECFDF5', border: '1px solid #A7F3D0', padding: '10px 14px', borderRadius: '8px', fontSize: '0.78rem', color: '#047857', display: 'flex', alignItems: 'center', gap: '8px' }}>
                        <CheckCircle size={16} />
                        <span>Monthly cut automatically applies to this employee's salary slip when running month-end payroll.</span>
                      </div>
                    </div>
                  )}
                </div>
              </div>

              {/* Loans Table */}
              <div className="glass-panel" style={{ padding: '20px' }}>
                <h4 style={{ fontSize: '0.95rem', fontWeight: 700, color: '#0F172A', marginBottom: '14px' }}>
                  Active Employee Loans & Deductions
                </h4>
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '0.82rem' }}>
                    <thead>
                      <tr style={{ background: '#F1F5F9', color: '#475569', textTransform: 'uppercase', fontSize: '0.72rem' }}>
                        <th style={{ padding: '10px 12px' }}>Emp Code</th>
                        <th style={{ padding: '10px 12px' }}>Employee</th>
                        <th style={{ padding: '10px 12px' }}>Type</th>
                        <th style={{ padding: '10px 12px' }}>Total Amount</th>
                        <th style={{ padding: '10px 12px' }}>Monthly Deduction</th>
                        <th style={{ padding: '10px 12px' }}>Remaining Balance</th>
                        <th style={{ padding: '10px 12px' }}>Tenure</th>
                        <th style={{ padding: '10px 12px' }}>Status</th>
                        <th style={{ padding: '10px 12px', textAlign: 'center' }}>Action</th>
                      </tr>
                    </thead>
                    <tbody>
                      {loansList.map((loan) => (
                        <tr key={loan.id} style={{ borderBottom: '1px solid #E2E8F0' }}>
                          <td style={{ padding: '10px 12px', fontWeight: 700, color: '#0D9488' }}>{loan.emp_code}</td>
                          <td style={{ padding: '10px 12px', color: '#0F172A', fontWeight: 600 }}>{loan.emp_name} ({loan.department})</td>
                          <td style={{ padding: '10px 12px' }}>{loan.loan_type}</td>
                          <td style={{ padding: '10px 12px', fontWeight: 600 }}>₹{loan.total_amount.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: loan.status === 'Active' ? '#BE123C' : '#64748B', fontWeight: 700 }}>
                            {loan.status === 'Active' ? `₹${loan.monthly_deduction.toLocaleString('en-IN')}/mo` : '₹0 (Stopped)'}
                          </td>
                          <td style={{ padding: '10px 12px', color: loan.status === 'Active' ? '#D97706' : '#059669', fontWeight: 700 }}>
                            ₹{loan.remaining_balance.toLocaleString('en-IN')}
                          </td>
                          <td style={{ padding: '10px 12px', color: '#64748B' }}>{loan.tenure_months} Months</td>
                          <td style={{ padding: '10px 12px' }}>
                            <span className={loan.status === 'Active' ? 'badge badge-present' : 'badge badge-sunday'}>{loan.status}</span>
                          </td>
                          <td style={{ padding: '10px 12px', textAlign: 'center' }}>
                            {loan.status === 'Active' && hasPerm('loans_advances') ? (
                              <button
                                onClick={() => handleClearLoan(loan)}
                                style={{
                                  padding: '4px 10px',
                                  background: '#EFF6FF',
                                  border: '1px solid #BFDBFE',
                                  color: '#0066CC',
                                  borderRadius: '6px',
                                  fontSize: '0.74rem',
                                  fontWeight: 700,
                                  cursor: 'pointer'
                                }}
                              >
                                Clear Loan
                              </button>
                            ) : (
                              <span style={{ fontSize: '0.72rem', color: '#059669', fontWeight: 700 }}>Cleared</span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* TAB 4: MONTH-END PAYROLL & SALARY SLIP AUDIT */}
          {activeTab === 'payroll' && (hasPerm('monthly_deductions_payroll') || hasPerm('pf_esi_calculating')) && (
            <div className="theme-payroll">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #ECFDF5 100%)', border: '1px solid #A7F3D0' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #059669 0%, #047857 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(5, 150, 105, 0.3)' }}>
                    <Receipt size={24} />
                  </div>
                  <div>
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#064E3B', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Month-End Payroll & Slips
                    </h2>
                  </div>
                </div>
              </div>
              {payrollSuccessMsg && (
                <div style={{ background: '#CCFBF1', border: '1px solid #0D9488', borderRadius: '10px', padding: '14px 20px', marginBottom: '20px', color: '#0F766E', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <CheckCircle size={20} />
                  <span>{payrollSuccessMsg}</span>
                </div>
              )}

              {!selectedEmp ? (
                <div style={{
                  padding: '48px 32px',
                  background: '#FFFFFF',
                  borderRadius: '16px',
                  border: '1.5px dashed #CBD7E3',
                  textAlign: 'center',
                  boxShadow: 'var(--shadow-sm)',
                  margin: '10px 0 24px 0'
                }}>
                  <div style={{ width: '56px', height: '56px', borderRadius: '14px', background: '#FEF3C7', color: '#D97706', display: 'flex', alignItems: 'center', justifyContent: 'center', margin: '0 auto 16px auto' }}>
                    <Receipt size={28} />
                  </div>
                  <h3 style={{ fontSize: '1.2rem', fontWeight: 800, color: '#172B45', marginBottom: '14px' }}>
                    Select an employee for payroll calculation
                  </h3>
                  <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap' }}>
                    {employees.slice(0, 5).map(e => (
                      <button
                        key={e.emp_code}
                        onClick={() => setSelectedEmp(e.emp_code)}
                        style={{
                          padding: '7px 14px',
                          borderRadius: '8px',
                          background: '#F5F8FC',
                          border: '1px solid #CBD7E3',
                          color: '#0874BD',
                          fontSize: '0.82rem',
                          fontWeight: 700,
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px'
                        }}
                      >
                        <UserCheck size={14} /> {e.name} ({e.emp_code})
                      </button>
                    ))}
                  </div>
                </div>
              ) : payrollPreview ? (
                <div>
                  {/* Standardized Executive Monthly Payroll Statement */}
                  <div className="lux-card" style={{ padding: '24px 28px', border: '1px solid #E2E8F0', borderRadius: '14px', marginBottom: '22px', background: '#FFFFFF' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #E2E8F0', paddingBottom: '14px', marginBottom: '18px', flexWrap: 'wrap', gap: '12px' }}>
                      <div>
                        <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#0F172A', display: 'flex', alignItems: 'center', gap: '8px' }}>
                          <Receipt size={22} color="#059669" /> Monthly Salary Statement: {payrollPreview.employee.name} ({payrollPreview.employee.emp_code})
                        </h3>
                        <p style={{ fontSize: '0.78rem', color: '#68788D', marginTop: '2px' }}>
                          {payrollPreview.month_year} ({payrollPreview.daysInMonth} Days)
                        </p>
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                        {/* Payroll Month Quick Selector */}
                        <div style={{ display: 'flex', alignItems: 'center', background: '#F0FDF4', padding: '3px 8px', borderRadius: '8px', border: '1px solid #A7F3D0' }}>
                          <button
                            onClick={() => {
                              const [y, m] = selectedMonth.split('-').map(Number);
                              const prevDate = new Date(y, m - 2, 1);
                              setSelectedMonth(`${prevDate.getFullYear()}-${String(prevDate.getMonth() + 1).padStart(2, '0')}`);
                            }}
                            style={{ padding: '4px 8px', background: '#FFFFFF', border: '1px solid #A7F3D0', borderRadius: '6px', color: '#059669', fontWeight: 700, fontSize: '0.75rem', cursor: 'pointer' }}
                          >
                            ◀ Prev
                          </button>
                          <span style={{ padding: '0 10px', fontSize: '0.8rem', fontWeight: 800, color: '#064E3B' }}>
                            {selectedMonth}
                          </span>
                          <button
                            onClick={() => {
                              const [y, m] = selectedMonth.split('-').map(Number);
                              const nextDate = new Date(y, m, 1);
                              setSelectedMonth(`${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}`);
                            }}
                            style={{ padding: '4px 8px', background: '#FFFFFF', border: '1px solid #A7F3D0', borderRadius: '6px', color: '#059669', fontWeight: 700, fontSize: '0.75rem', cursor: 'pointer' }}
                          >
                            Next ▶
                          </button>
                        </div>
                        <span className="badge badge-holiday">{payrollPreview.employee.department}</span>
                      </div>
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(360px, 1fr))', gap: '20px' }}>
                      {/* Table 1: Earnings */}
                      <div style={{ background: '#F8FAFC', border: '1px solid #E2E8F0', borderRadius: '10px', overflow: 'hidden' }}>
                        <div style={{ background: '#EFF6FF', padding: '10px 16px', borderBottom: '1px solid #BFDBFE', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <strong style={{ fontSize: '0.85rem', color: '#0066CC', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                            1. Fixed Base Salary & Earnings
                          </strong>
                          <span style={{ fontSize: '0.72rem', color: '#1E40AF', fontWeight: 700 }}>₹{payrollPreview.breakdown.dailyRate}/day</span>
                        </div>
                        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '0.82rem' }}>
                          <tbody>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Fixed Basic Salary</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#0F172A' }}>₹{payrollPreview.breakdown.baseSalary?.toLocaleString('en-IN')}</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Days in Month / Per-Day Salary</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 600 }}>{payrollPreview.daysInMonth} Days (₹{payrollPreview.breakdown.dailyRate}/day)</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Casual Leave (1 CL Allowed/Mo)</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 600, color: '#0284C7' }}>1 Day Paid Quota ({payrollPreview.stats?.paidCLTaken || 0} Used)</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Approved Holidays & Sundays</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 600, color: '#047857' }}>{payrollPreview.stats?.holidays || 0} Holidays + {payrollPreview.stats?.sundays || 0} Offs</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Overtime Commission (+{payrollPreview.stats?.otHours || 0}h @ ₹{payrollPreview.breakdown.otHourlyRate}/h)</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#047857' }}>+₹{payrollPreview.breakdown.otAmount?.toLocaleString('en-IN')}</td>
                            </tr>
                            <tr style={{ background: '#FFFFFF' }}>
                              <td style={{ padding: '10px 16px', fontWeight: 800, color: '#047857' }}>Gross Total Earnings</td>
                              <td style={{ padding: '10px 16px', textAlign: 'right', fontWeight: 900, color: '#047857', fontSize: '0.98rem' }}>₹{payrollPreview.breakdown.grossEarnings?.toLocaleString('en-IN')}</td>
                            </tr>
                          </tbody>
                        </table>
                      </div>

                      {/* Table 2: Deductions */}
                      <div style={{ background: '#F8FAFC', border: '1px solid #E2E8F0', borderRadius: '10px', overflow: 'hidden' }}>
                        <div style={{ background: '#FFF1F2', padding: '10px 16px', borderBottom: '1px solid #FECDD3', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <strong style={{ fontSize: '0.85rem', color: '#BE123C', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                            2. End-of-Month Deductions
                          </strong>
                          <span style={{ fontSize: '0.72rem', color: '#BE123C', fontWeight: 700 }}>Statutory & Recoveries</span>
                        </div>
                        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '0.82rem' }}>
                          <tbody>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Provident Fund (PF - 12% Basic)</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#BE123C' }}>-₹{payrollPreview.breakdown.pfDeduction?.toLocaleString('en-IN')}</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Employee State Insurance (ESI)</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#BE123C' }}>-₹{payrollPreview.breakdown.esiDeduction?.toLocaleString('en-IN')}</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Loan / Salary Advance Deduction</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#BE123C' }}>-₹{payrollPreview.breakdown.loanAdvanceDeduction?.toLocaleString('en-IN')}</td>
                            </tr>
                            <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                              <td style={{ padding: '9px 16px', color: '#475569' }}>Less Duty / Late Departure Deduction</td>
                              <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#BE123C' }}>-₹{payrollPreview.breakdown.lessDutyDeduction?.toLocaleString('en-IN')}</td>
                            </tr>
                            {payrollPreview.breakdown.lopDeduction > 0 && (
                              <tr style={{ borderBottom: '1px solid #F1F5F9' }}>
                                <td style={{ padding: '9px 16px', color: '#475569' }}>Loss of Pay (LOP Days)</td>
                                <td style={{ padding: '9px 16px', textAlign: 'right', fontWeight: 700, color: '#BE123C' }}>-₹{payrollPreview.breakdown.lopDeduction?.toLocaleString('en-IN')}</td>
                              </tr>
                            )}
                            <tr style={{ background: '#FFFFFF' }}>
                              <td style={{ padding: '10px 16px', fontWeight: 800, color: '#BE123C' }}>Total Applied Deductions</td>
                              <td style={{ padding: '10px 16px', textAlign: 'right', fontWeight: 900, color: '#BE123C', fontSize: '0.98rem' }}>-₹{payrollPreview.breakdown.totalDeductions?.toLocaleString('en-IN')}</td>
                            </tr>
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>

                  {/* Net Pay Callout & Finalize Action */}
                  <div className="glass-panel" style={{ padding: '24px 30px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '20px', background: 'linear-gradient(135deg, #ECFDF5 0%, #FFFFFF 100%)', border: '1px solid #A7F3D0', marginBottom: '28px' }}>
                    <div>
                      <span style={{ fontSize: '0.8rem', color: '#475569', fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.05em' }}>
                        Net Payable Monthly Salary for {payrollPreview.employee.name}
                      </span>
                      <div style={{ fontSize: '2.2rem', fontWeight: 800, color: '#047857', marginTop: '4px' }}>
                        ₹{payrollPreview.breakdown.netPayable.toLocaleString('en-IN')}/-
                      </div>
                      <div style={{ fontSize: '0.8rem', color: '#475569' }}>
                        Fixed Base ₹{payrollPreview.breakdown.baseSalary} + OT ₹{payrollPreview.breakdown.otAmount} - Deductions ₹{payrollPreview.breakdown.totalDeductions}
                      </div>
                    </div>

                    <div style={{ display: 'flex', gap: '12px' }}>
                      {(() => {
                        const isFinalizedRecord = payrollHistory.some(
                          p => p.emp_code === payrollPreview.employee.emp_code && p.month_year === payrollPreview.month_year
                        );

                        return (
                          <>
                            {/* Edit Button: Disabled and locked if already finalized and submitted to Super Admin */}
                            {!isFinalizedRecord && (
                              <button
                                onClick={() => {
                                  setEditingPayrollModal({
                                    pfDeduction: payrollPreview.breakdown.pfDeduction || 0,
                                    esiDeduction: payrollPreview.breakdown.esiDeduction || 0,
                                    loanAdvanceDeduction: payrollPreview.breakdown.loanAdvanceDeduction || 0,
                                    lessDutyDeduction: payrollPreview.breakdown.lessDutyDeduction || 0,
                                    otAmount: payrollPreview.breakdown.otAmount || 0,
                                    otherDeductions: payrollPreview.breakdown.otherDeductions || 0
                                  });
                                }}
                                style={{
                                  padding: '13px 20px',
                                  borderRadius: '10px',
                                  background: '#EFF6FF',
                                  border: '1.5px solid #3B82F6',
                                  color: '#1D4ED8',
                                  fontWeight: 800,
                                  fontSize: '0.92rem',
                                  cursor: 'pointer',
                                  display: 'flex',
                                  alignItems: 'center',
                                  gap: '8px',
                                  boxShadow: '0 2px 8px rgba(59, 130, 246, 0.15)',
                                  transition: 'all 0.15s ease'
                                }}
                              >
                                <Edit2 size={18} />
                                Edit / Adjust Calculations
                              </button>
                            )}

                            {/* Finalize Button: Grayed out and locked once verified & sent to Super Admin */}
                            <button
                              onClick={!isFinalizedRecord ? handleFinalizePayroll : undefined}
                              disabled={isFinalizedRecord}
                              style={{
                                padding: '13px 24px',
                                borderRadius: '10px',
                                background: isFinalizedRecord
                                  ? '#94A3B8'
                                  : 'linear-gradient(135deg, #0D9488, #2563EB)',
                                color: '#FFFFFF',
                                fontWeight: 800,
                                fontSize: '0.95rem',
                                border: 'none',
                                cursor: isFinalizedRecord ? 'not-allowed' : 'pointer',
                                display: 'flex',
                                alignItems: 'center',
                                gap: '8px',
                                boxShadow: isFinalizedRecord ? 'none' : '0 4px 14px rgba(13,148,136,0.3)',
                                opacity: isFinalizedRecord ? 0.85 : 1
                              }}
                            >
                              <CheckCircle size={20} />
                              {isFinalizedRecord
                                ? '✓ Finalized & Sent to Super Admin (Locked)'
                                : 'Finalize Month Deductions & Save Record'}
                            </button>
                          </>
                        );
                      })()}

                      <button
                        onClick={async () => {
                          let dataToUse = payrollPreview;
                          if (!dataToUse || dataToUse.employee.emp_code !== selectedEmp) {
                            try {
                              const res = await fetch(`${API_BASE}/payroll/calculate?emp_code=${selectedEmp}&month_year=${selectedMonth}`, {
                                headers: { Authorization: `Bearer ${token}` }
                              });
                              if (res.ok) {
                                dataToUse = await res.json();
                                setPayrollPreview(dataToUse);
                              }
                            } catch (e) {
                              console.error(e);
                            }
                          }

                          if (dataToUse && dataToUse.employee) {
                            const success = generateSalarySlipPDF(dataToUse.employee, dataToUse, selectedMonth);
                            if (success) triggerNotify(`Downloaded standardized Salary Slip PDF for ${dataToUse.employee.name}!`);
                          } else {
                            alert('Unable to load payroll calculation for download.');
                          }
                        }}
                        style={{
                          padding: '13px 20px',
                          borderRadius: '10px',
                          background: '#FFFFFF',
                          border: '1px solid #CBD5E1',
                          color: '#0284C7',
                          fontWeight: 700,
                          fontSize: '0.95rem',
                          cursor: 'pointer',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          boxShadow: '0 2px 6px rgba(0,0,0,0.05)'
                        }}
                      >
                        <Download size={18} />
                        Export Standard PDF Slip
                      </button>
                    </div>
                  </div>
                </div>
              ) : null}

              {/* Payroll Records History */}
              <div className="glass-panel" style={{ padding: '20px' }}>
                <h4 style={{ fontSize: '0.95rem', fontWeight: 700, color: '#0F172A', marginBottom: '14px' }}>
                  Stored Monthly Salary Slips History
                </h4>
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '0.82rem' }}>
                    <thead>
                      <tr style={{ background: '#F1F5F9', color: '#475569', textTransform: 'uppercase', fontSize: '0.72rem' }}>
                        <th style={{ padding: '10px 12px' }}>Month</th>
                        <th style={{ padding: '10px 12px' }}>Employee</th>
                        <th style={{ padding: '10px 12px' }}>Base Salary</th>
                        <th style={{ padding: '10px 12px' }}>OT Pay</th>
                        <th style={{ padding: '10px 12px' }}>PF (12%)</th>
                        <th style={{ padding: '10px 12px' }}>ESI</th>
                        <th style={{ padding: '10px 12px' }}>Loan Deduct</th>
                        <th style={{ padding: '10px 12px' }}>Net Paid</th>
                        <th style={{ padding: '10px 12px' }}>Authorized By</th>
                        <th style={{ padding: '10px 12px' }}>Action</th>
                      </tr>
                    </thead>
                    <tbody>
                      {payrollHistory.length === 0 ? (
                        <tr>
                          <td colSpan={10} style={{ padding: '24px', textAlign: 'center', color: '#64748B', fontStyle: 'italic' }}>
                            No finalized slips stored for {selectedEmp ? selectedEmp : 'selected criteria'} yet. Click "Finalize & Record Deduction" above or export a standard PDF slip.
                          </td>
                        </tr>
                      ) : payrollHistory.map(p => (
                        <tr key={p.id} style={{ borderBottom: '1px solid #F1F5F9' }}>
                          <td style={{ padding: '10px 12px', fontWeight: 700, color: '#0F172A' }}>{p.month_year}</td>
                          <td style={{ padding: '10px 12px', fontWeight: 600 }}>{p.emp_name} ({p.emp_code})</td>
                          <td style={{ padding: '10px 12px' }}>₹{p.base_salary?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: '#047857' }}>+₹{p.ot_amount?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: '#BE123C' }}>-₹{p.pf_deduction?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: '#BE123C' }}>-₹{p.esi_deduction?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: '#BE123C' }}>-₹{p.loan_advance_deduction?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', fontWeight: 800, color: '#047857' }}>₹{p.net_payable_salary?.toLocaleString('en-IN')}</td>
                          <td style={{ padding: '10px 12px', color: '#64748B' }}>{p.finalized_by}</td>
                          <td style={{ padding: '10px 12px' }}>
                            <button
                              onClick={() => generateSalarySlipPDF({
                                emp_code: p.emp_code,
                                name: p.emp_name,
                                department: 'Printing Press',
                                designation: 'Press Staff'
                              }, {
                                month_year: p.month_year,
                                daysInMonth: 31,
                                stats: {
                                  presentDays: 26,
                                  holidays: 2,
                                  sundays: 4,
                                  leaveDays: 0,
                                  absentDays: 0,
                                  otHours: p.ot_amount > 0 ? (p.ot_amount / 100).toFixed(1) : 0
                                },
                                breakdown: {
                                  baseSalary: p.base_salary,
                                  otAmount: p.ot_amount,
                                  grossEarnings: p.base_salary + p.ot_amount,
                                  pfDeduction: p.pf_deduction,
                                  esiDeduction: p.esi_deduction,
                                  loanAdvanceDeduction: p.loan_advance_deduction,
                                  lessDutyDeduction: p.less_duty_deduction,
                                  absentDeduction: p.other_deductions,
                                  totalDeductions: p.pf_deduction + p.esi_deduction + p.loan_advance_deduction + p.less_duty_deduction + p.other_deductions,
                                  netPayable: p.net_payable_salary
                                }
                              }, p.month_year)}
                              style={{ background: '#FFFFFF', border: '1px solid #CBD5E1', color: '#0284C7', padding: '4px 10px', borderRadius: '6px', cursor: 'pointer', fontSize: '0.75rem', fontWeight: 600 }}
                            >
                              Download PDF
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          
          {/* TAB: DEDICATED CASUAL LEAVE (CL) & LEAVE AUDITING DASHBOARD */}
          {activeTab === 'leaves' && (user?.role === 'super_admin' || hasPerm('leave_cl_balance')) && (
            <div className="theme-leaves">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #FFFBEB 100%)', border: '1px solid #FDE68A' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #D97706 0%, #B45309 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(217, 119, 6, 0.3)' }}>
                    <Coffee size={24} />
                  </div>
                  <div>
                    
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#78350F', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      CL & Leave Balance Tracker
                    </h2>
                  </div>
                </div>
                <div>
                  <span style={{ fontSize: '0.8rem', padding: '5px 12px', borderRadius: '8px', background: '#F1F5F9', color: '#334155', fontWeight: 700 }}>
                    1 Day/Month • 12 Days/Year
                  </span>
                </div>
              </div>

              {/* Policy & Aggregate Summary Card */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '16px', marginBottom: '24px' }}>
                <div className="lux-card" style={{ padding: '18px 20px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                  <span style={{ color: '#64748B', fontSize: '0.74rem', fontWeight: 700, textTransform: 'uppercase' }}>Total Active Staff</span>
                  <div style={{ fontSize: '1.65rem', fontWeight: 800, color: '#0F172A', marginTop: '4px' }}>{employees.length}</div>
                </div>

                <div className="lux-card" style={{ padding: '18px 20px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                  <span style={{ color: '#64748B', fontSize: '0.74rem', fontWeight: 700, textTransform: 'uppercase' }}>Monthly CL Policy</span>
                  <div style={{ fontSize: '1.65rem', fontWeight: 800, color: '#047857', marginTop: '4px' }}>1 Day / Mo</div>
                </div>

                <div className="lux-card" style={{ padding: '18px 20px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                  <span style={{ color: '#64748B', fontSize: '0.74rem', fontWeight: 700, textTransform: 'uppercase' }}>Excess Leaves</span>
                  <div style={{ fontSize: '1.65rem', fontWeight: 800, color: '#DC2626', marginTop: '4px' }}>LOP Deduction</div>
                </div>

                <div className="lux-card" style={{ padding: '18px 20px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                  <span style={{ color: '#64748B', fontSize: '0.74rem', fontWeight: 700, textTransform: 'uppercase' }}>Month</span>
                  <div style={{ fontSize: '1.45rem', fontWeight: 800, color: '#1E40AF', marginTop: '4px' }}>{selectedMonth}</div>
                </div>
              </div>

              {/* Master Leave Audit & Balance Reconciliation Table */}
              <div className="lux-card" style={{ padding: '24px 28px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px', flexWrap: 'wrap', gap: '14px' }}>
                  <div>
                    <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#1E293B', display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <Calendar size={18} color="#D97706" /> Staff Leave Balances ({selectedMonth})
                    </h3>
                  </div>
                </div>

                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '0.88rem' }}>
                    <thead>
                      <tr style={{ background: '#F8FAFC', borderBottom: '2px solid #E2E8F0', color: '#475569', fontSize: '0.78rem', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                        <th style={{ padding: '12px 16px' }}>Staff Details</th>
                        <th style={{ padding: '12px 16px' }}>Department</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>CL Used This Month</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Excess Leaves (LOP)</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Remaining CL Balance</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Annual Allotment</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Action</th>
                      </tr>
                    </thead>
                    <tbody>
                      {employees.map((emp) => {
                        const clBal = Number(emp.cl_balance !== undefined ? emp.cl_balance : 7);
                        // In standard monthly simulation, 0 or 1 CL used in cycle
                        const clUsedInMonth = (emp.emp_code === 'EMP102' || emp.emp_code === 'EMP105') ? 1 : 0;
                        const excessLeaves = (emp.emp_code === 'EMP104') ? 1 : 0;

                        return (
                          <tr key={emp.emp_code} style={{ borderBottom: '1px solid #F1F5F9', transition: 'background 0.15s ease' }}>
                            <td style={{ padding: '14px 16px' }}>
                              <div style={{ fontWeight: 800, color: '#0F172A', fontSize: '0.92rem' }}>{emp.name}</div>
                              <div style={{ fontSize: '0.75rem', color: '#64748B' }}>Code: {emp.emp_code} • {emp.designation || 'Staff Specialist'}</div>
                            </td>
                            <td style={{ padding: '14px 16px' }}>
                              <span style={{ fontSize: '0.84rem', fontWeight: 600, color: '#334155' }}>{emp.department || 'Operations'}</span>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <span style={{
                                padding: '4px 12px',
                                borderRadius: '12px',
                                background: clUsedInMonth > 0 ? '#FEF3C7' : '#F1F5F9',
                                color: clUsedInMonth > 0 ? '#92400E' : '#475569',
                                fontWeight: 800,
                                fontSize: '0.82rem',
                                border: clUsedInMonth > 0 ? '1px solid #FCD34D' : '1px solid #E2E8F0'
                              }}>
                                {clUsedInMonth} Day{clUsedInMonth === 1 ? '' : 's'} (Approved CL)
                              </span>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <span style={{
                                padding: '4px 12px',
                                borderRadius: '12px',
                                background: excessLeaves > 0 ? '#FEE2E2' : '#F1F5F9',
                                color: excessLeaves > 0 ? '#DC2626' : '#64748B',
                                fontWeight: 800,
                                fontSize: '0.82rem',
                                border: excessLeaves > 0 ? '1px solid #FECACA' : '1px solid #E2E8F0'
                              }}>
                                {excessLeaves > 0 ? `${excessLeaves} Day (Salary Deduct / LOP)` : '0 Days (Nil)'}
                              </span>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <div style={{ fontSize: '1.15rem', fontWeight: 800, color: '#D97706' }}>
                                {clBal} Days
                              </div>
                              <span style={{ fontSize: '0.72rem', color: '#059669', fontWeight: 600 }}>Active Balance</span>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center', color: '#64748B', fontWeight: 700, fontSize: '0.85rem' }}>
                              12 Days / Year
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <button
                                onClick={() => {
                                  setEditingClEmp(emp);
                                  setNewClVal(String(clBal));
                                }}
                                style={{
                                  padding: '7px 14px',
                                  borderRadius: '8px',
                                  background: '#FFFBEB',
                                  border: '1px solid #FCD34D',
                                  color: '#B45309',
                                  fontSize: '0.82rem',
                                  fontWeight: 700,
                                  cursor: 'pointer',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '6px'
                                }}
                              >
                                <Edit2 size={13} /> Adjust CL Quota
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* Edit / Adjust Payroll & Deductions Modal */}
          {editingPayrollModal && payrollPreview && (
            <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.55)', backdropFilter: 'blur(4px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999, padding: '20px' }}>
              <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '520px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '14px', boxShadow: '0 20px 45px rgba(15, 23, 42, 0.18)' }}>
                <div style={{ padding: '18px 24px', background: '#F0FDF4', borderBottom: '1px solid #BBF7D0', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <Edit2 size={18} color="#059669" />
                    <h3 style={{ fontSize: '1.05rem', fontWeight: 800, color: '#064E3B' }}>Edit Calculations & Deductions</h3>
                  </div>
                  <button onClick={() => setEditingPayrollModal(null)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: '#047857' }}>
                    <X size={18} />
                  </button>
                </div>
                
                <div style={{ padding: '20px 24px' }}>
                  <div style={{ marginBottom: '16px', padding: '10px 14px', background: '#F8FAFC', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                    <strong style={{ fontSize: '0.92rem', color: '#0F172A' }}>{payrollPreview.employee.name} ({payrollPreview.employee.emp_code})</strong>
                    <div style={{ fontSize: '0.78rem', color: '#64748B' }}>Fixed Gross Base: ₹{payrollPreview.breakdown.baseSalary?.toLocaleString('en-IN')} • Month: {payrollPreview.month_year}</div>
                  </div>

                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px', marginBottom: '16px' }}>
                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        PF DEDUCTION (12%)
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.pfDeduction}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, pfDeduction: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none' }}
                      />
                    </div>

                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        ESI DEDUCTION (0.75%)
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.esiDeduction}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, esiDeduction: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none' }}
                      />
                    </div>

                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        LOAN / ADVANCE RECOVERY
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.loanAdvanceDeduction}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, loanAdvanceDeduction: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none' }}
                      />
                    </div>

                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        LESS DUTY / LOP DEDUCTION
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.lessDutyDeduction}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, lessDutyDeduction: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none' }}
                      />
                    </div>

                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        OVERTIME EARNINGS (+)
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.otAmount}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, otAmount: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none', color: '#047857' }}
                      />
                    </div>

                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>
                        OTHER CUSTOM DEDUCTIONS (-)
                      </label>
                      <input
                        type="number"
                        value={editingPayrollModal.otherDeductions}
                        onChange={(e) => setEditingPayrollModal({ ...editingPayrollModal, otherDeductions: Number(e.target.value) || 0 })}
                        style={{ width: '100%', padding: '8px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.9rem', fontWeight: 700, outline: 'none', color: '#BE123C' }}
                      />
                    </div>
                  </div>

                  {/* Dynamic Net Pay Preview */}
                  {(() => {
                    const gross = Number(payrollPreview.breakdown.baseSalary || 0) + Number(editingPayrollModal.otAmount || 0);
                    const totalDeducts = Number(editingPayrollModal.pfDeduction || 0) +
                                         Number(editingPayrollModal.esiDeduction || 0) +
                                         Number(editingPayrollModal.loanAdvanceDeduction || 0) +
                                         Number(editingPayrollModal.lessDutyDeduction || 0) +
                                         Number(editingPayrollModal.otherDeductions || 0);
                    const net = gross - totalDeducts;
                    return (
                      <div style={{ background: '#ECFDF5', border: '1px solid #A7F3D0', padding: '12px 16px', borderRadius: '8px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '18px' }}>
                        <span style={{ fontSize: '0.82rem', fontWeight: 700, color: '#065F46' }}>Recomputed Net Payable:</span>
                        <span style={{ fontSize: '1.25rem', fontWeight: 900, color: '#047857' }}>₹{net.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                      </div>
                    );
                  })()}

                  <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
                    <button
                      onClick={() => setEditingPayrollModal(null)}
                      style={{ padding: '8px 16px', borderRadius: '8px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                    >
                      Cancel
                    </button>
                    <button
                      onClick={() => {
                        const gross = Number(payrollPreview.breakdown.baseSalary || 0) + Number(editingPayrollModal.otAmount || 0);
                        const totalDeducts = Number(editingPayrollModal.pfDeduction || 0) +
                                             Number(editingPayrollModal.esiDeduction || 0) +
                                             Number(editingPayrollModal.loanAdvanceDeduction || 0) +
                                             Number(editingPayrollModal.lessDutyDeduction || 0) +
                                             Number(editingPayrollModal.otherDeductions || 0);
                        const net = gross - totalDeducts;

                        setPayrollPreview({
                          ...payrollPreview,
                          breakdown: {
                            ...payrollPreview.breakdown,
                            pfDeduction: editingPayrollModal.pfDeduction,
                            esiDeduction: editingPayrollModal.esiDeduction,
                            loanAdvanceDeduction: editingPayrollModal.loanAdvanceDeduction,
                            lessDutyDeduction: editingPayrollModal.lessDutyDeduction,
                            otAmount: editingPayrollModal.otAmount,
                            otherDeductions: editingPayrollModal.otherDeductions,
                            grossEarnings: gross,
                            totalDeductions: totalDeducts,
                            netPayable: net
                          }
                        });
                        setEditingPayrollModal(null);
                        triggerNotify('Updated calculations & deductions applied to live statement!');
                      }}
                      style={{ padding: '8px 18px', borderRadius: '8px', background: '#059669', border: 'none', color: '#FFFFFF', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                    >
                      <Check size={16} /> Apply Changes
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Quick Modal for Adjusting Employee CL Balance */}
          {editingClEmp && (
            <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.55)', backdropFilter: 'blur(4px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999, padding: '20px' }}>
              <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '440px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '14px', boxShadow: '0 20px 45px rgba(15, 23, 42, 0.18)' }}>
                <div style={{ padding: '18px 22px', background: '#FFFBEB', borderBottom: '1px solid #FDE68A', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <Coffee size={18} color="#D97706" />
                    <h3 style={{ fontSize: '1rem', fontWeight: 800, color: '#78350F' }}>Adjust CL Balance</h3>
                  </div>
                  <button onClick={() => setEditingClEmp(null)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: '#92400E' }}>
                    <X size={18} />
                  </button>
                </div>
                <div style={{ padding: '20px 22px' }}>
                  <div style={{ marginBottom: '14px' }}>
                    <strong style={{ fontSize: '0.92rem', color: '#0F172A' }}>{editingClEmp.name}</strong>
                    <div style={{ fontSize: '0.78rem', color: '#64748B' }}>Employee Code: {editingClEmp.emp_code}</div>
                  </div>

                  <label style={{ display: 'block', fontSize: '0.78rem', fontWeight: 700, color: '#475569', marginBottom: '6px' }}>
                    NEW CASUAL LEAVE (CL) AVAILABLE DAYS
                  </label>
                  <input
                    type="number"
                    min="0"
                    max="30"
                    value={newClVal}
                    onChange={(e) => setNewClVal(e.target.value)}
                    style={{ width: '100%', padding: '9px 12px', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.95rem', fontWeight: 700, outline: 'none' }}
                  />

                  <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '20px' }}>
                    <button
                      onClick={() => setEditingClEmp(null)}
                      style={{ padding: '8px 16px', borderRadius: '8px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                    >
                      Cancel
                    </button>
                    <button
                      onClick={() => handleUpdateClBalance(editingClEmp.emp_code, newClVal)}
                      disabled={isUpdatingCl}
                      style={{ padding: '8px 18px', borderRadius: '8px', background: '#D97706', border: 'none', color: '#FFFFFF', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                    >
                      {isUpdatingCl ? <RefreshCw className="animate-spin" size={15} /> : <Check size={15} />}
                      Save CL Balance
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* TAB: STANDARDIZED PDF REPORTS & DOCUMENT CENTER */}
          {activeTab === 'reports' && (user?.role === 'super_admin' || hasPerm('reports_and_slips')) && (
            <div className="theme-reports">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #EFF6FF 100%)', border: '1px solid #BFDBFE' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #1E40AF 0%, #1D4ED8 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(30, 64, 175, 0.3)' }}>
                    <FileText size={24} />
                  </div>
                  <div>
                    
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#0F172A', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Standardized PDF Reports & Slips
                    </h2>
                  </div>
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                  <button
                    onClick={() => {
                      // Batch download all staff salary slips
                      employees.forEach((emp, i) => {
                        setTimeout(() => {
                          const bSal = Number(emp.base_salary || 25000);
                          const pf = Math.round(bSal * 0.12);
                          const esi = Math.round(bSal * 0.0075);
                          const daysInM = 31;
                          const dataToUse = {
                            employee: emp,
                            month_year: selectedMonth,
                            daysInMonth: daysInM,
                            stats: { presentDays: 26, holidays: 2, sundays: 4, leaveDays: 0, absentDays: 0, totalLOPDays: 0, otHours: 0, lessDutyHours: 0 },
                            breakdown: {
                              baseSalary: bSal,
                              dailyRate: Math.round(bSal / daysInM),
                              hourlyRate: Math.round(bSal / (daysInM * 8)),
                              otAmount: 0,
                              pfDeduction: pf,
                              esiDeduction: esi,
                              loanAdvanceDeduction: 0,
                              lessDutyDeduction: 0,
                              lopDeduction: 0,
                              grossEarnings: bSal,
                              totalDeductions: pf + esi,
                              netPayable: bSal - (pf + esi)
                            }
                          };
                          generateSalarySlipPDF(emp, dataToUse, selectedMonth);
                        }, i * 250);
                      });
                      triggerNotify(`Initiated batch generation for all ${employees.length} employees!`);
                    }}
                    style={{ padding: '9px 16px', borderRadius: '8px', background: '#10263D', color: '#FFFFFF', border: 'none', fontSize: '0.82rem', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                  >
                    <Download size={14} /> Download All ({selectedMonth})
                  </button>
                </div>
              </div>

              {/* Quick Generation Hero Card */}
              <div className="lux-card" style={{ padding: '24px 28px', marginBottom: '24px', background: '#FFFFFF', border: '1px solid #E2E8F0' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '16px', marginBottom: '20px' }}>
                  <div>
                    <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#1E293B', display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <FileSpreadsheet size={20} color="#1E40AF" /> Monthly Reports & Payslips ({selectedMonth})
                    </h3>
                  </div>
                </div>

                {/* Staff Quick Action Table for Batch / Single Downloads */}
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: 'left', fontSize: '0.88rem' }}>
                    <thead>
                      <tr style={{ background: '#F8FAFC', borderBottom: '2px solid #E2E8F0', color: '#475569', fontSize: '0.78rem', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                        <th style={{ padding: '12px 16px' }}>Staff Details</th>
                        <th style={{ padding: '12px 16px' }}>Designation & Dept</th>
                        <th style={{ padding: '12px 16px' }}>Base Fixed Salary</th>
                        <th style={{ padding: '12px 16px' }}>Statutory PF & ESI</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Attendance Register</th>
                        <th style={{ padding: '12px 16px', textAlign: 'center' }}>Salary Slip (Payslip)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {employees.map((emp) => {
                        const bSal = Number(emp.base_salary || 25000);
                        const pf = Math.round(bSal * 0.12);
                        const esi = Math.round(bSal * 0.0075);
                        return (
                          <tr key={emp.emp_code} style={{ borderBottom: '1px solid #F1F5F9', transition: 'background 0.15s ease' }}>
                            <td style={{ padding: '14px 16px' }}>
                              <div style={{ fontWeight: 800, color: '#0F172A', fontSize: '0.92rem' }}>{emp.name}</div>
                              <div style={{ fontSize: '0.75rem', color: '#64748B' }}>Code: {emp.emp_code}</div>
                            </td>
                            <td style={{ padding: '14px 16px' }}>
                              <div style={{ fontWeight: 700, color: '#334155' }}>{emp.designation || 'Staff Specialist'}</div>
                              <div style={{ fontSize: '0.76rem', color: '#64748B' }}>{emp.department || 'Operations'}</div>
                            </td>
                            <td style={{ padding: '14px 16px' }}>
                              <div style={{ fontWeight: 800, color: '#0F172A' }}>₹{bSal.toLocaleString('en-IN')}</div>
                              <div style={{ fontSize: '0.74rem', color: '#059669', fontWeight: 600 }}>Active Roster</div>
                            </td>
                            <td style={{ padding: '14px 16px' }}>
                              <div style={{ fontSize: '0.8rem', color: '#334155', fontWeight: 700 }}>PF: ₹{pf.toLocaleString('en-IN')}</div>
                              <div style={{ fontSize: '0.8rem', color: '#334155', fontWeight: 700 }}>ESI: ₹{esi.toLocaleString('en-IN')}</div>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <button
                                onClick={async () => {
                                  setSelectedEmp(emp.emp_code);
                                  let dataToUse = attendanceData;
                                  if (!dataToUse || dataToUse.employee?.emp_code !== emp.emp_code) {
                                    try {
                                      const res = await fetch(`${API_BASE}/attendance/monthly?emp_code=${emp.emp_code}&month_year=${selectedMonth}`, {
                                        headers: { Authorization: `Bearer ${token}` }
                                      });
                                      if (res.ok) {
                                        dataToUse = await res.json();
                                        setAttendanceData(dataToUse);
                                      }
                                    } catch (e) {
                                      console.error(e);
                                    }
                                  }

                                  if (!dataToUse || !dataToUse.records || dataToUse.records.length === 0) {
                                    const mockDays = 31;
                                    const mockRecs = [];
                                    for (let d = 1; d <= mockDays; d++) {
                                      const dayStr = String(d).padStart(2, '0');
                                      const dateStr = `${selectedMonth}-${dayStr}`;
                                      const dayOfWeek = new Date(dateStr).getDay();
                                      const isSunday = dayOfWeek === 0;
                                      mockRecs.push({
                                        date: dateStr,
                                        day_name: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][dayOfWeek],
                                        punch_in: isSunday ? null : '09:00:00',
                                        lunch_out: isSunday ? null : '14:00:00',
                                        lunch_in: isSunday ? null : '14:30:00',
                                        punch_out: isSunday ? null : '19:00:00',
                                        lunch_duration_mins: isSunday ? 0 : 30,
                                        normal_work_hours: isSunday ? 0 : 9.5,
                                        ot_hours: 0,
                                        less_duty_hours: 0,
                                        status: isSunday ? 'Sunday' : 'Present',
                                        remarks: isSunday ? 'Weekly Off' : 'Biometric OK'
                                      });
                                    }
                                    dataToUse = {
                                      employee: emp,
                                      month_year: selectedMonth,
                                      summary: {
                                        totalDays: 31,
                                        presentDays: 26,
                                        holidays: 1,
                                        sundays: 4,
                                        paidLeaves: 0,
                                        absentDays: 0,
                                        totalOTHours: 0,
                                        totalLessDutyHours: 0
                                      },
                                      records: mockRecs
                                    };
                                  }

                                  const success = generateMonthlyAttendancePDF(dataToUse.employee || emp, dataToUse.records, dataToUse.summary, selectedMonth);
                                  if (success) triggerNotify(`Downloaded standardized Attendance Register for ${emp.name}!`);
                                }}
                                style={{
                                  padding: '8px 14px',
                                  borderRadius: '8px',
                                  background: '#EFF6FF',
                                  border: '1px solid #BFDBFE',
                                  color: '#1E40AF',
                                  fontSize: '0.82rem',
                                  fontWeight: 700,
                                  cursor: 'pointer',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '6px'
                                }}
                              >
                                <Download size={14} /> Download PDF
                              </button>
                            </td>
                            <td style={{ padding: '14px 16px', textAlign: 'center' }}>
                              <button
                                onClick={async () => {
                                  setSelectedEmp(emp.emp_code);
                                  let dataToUse = null;
                                  try {
                                    const res = await fetch(`${API_BASE}/payroll/calculate?emp_code=${emp.emp_code}&month_year=${selectedMonth}`, {
                                      headers: { Authorization: `Bearer ${token}` }
                                    });
                                    if (res.ok) {
                                      dataToUse = await res.json();
                                      setPayrollPreview(dataToUse);
                                    }
                                  } catch (e) {
                                    console.error(e);
                                  }

                                  if (!dataToUse || !dataToUse.employee) {
                                    const daysInM = 31;
                                    dataToUse = {
                                      employee: emp,
                                      month_year: selectedMonth,
                                      daysInMonth: daysInM,
                                      stats: {
                                        presentDays: 26,
                                        holidays: 2,
                                        sundays: 4,
                                        leaveDays: 0,
                                        absentDays: 0,
                                        totalLOPDays: 0,
                                        otHours: 0,
                                        lessDutyHours: 0
                                      },
                                      breakdown: {
                                        baseSalary: bSal,
                                        dailyRate: Math.round(bSal / daysInM),
                                        hourlyRate: Math.round(bSal / (daysInM * 8)),
                                        otAmount: 0,
                                        pfDeduction: pf,
                                        esiDeduction: esi,
                                        loanAdvanceDeduction: 0,
                                        lessDutyDeduction: 0,
                                        lopDeduction: 0,
                                        grossEarnings: bSal,
                                        totalDeductions: pf + esi,
                                        netPayable: bSal - (pf + esi)
                                      }
                                    };
                                  }

                                  const success = generateSalarySlipPDF(dataToUse.employee, dataToUse, selectedMonth);
                                  if (success) {
                                    triggerNotify(`Downloaded standardized Salary Slip for ${emp.name}!`);
                                  } else {
                                    triggerAlertModal('Download Error', 'Could not generate the PDF file.');
                                  }
                                }}
                                className="btn-indigo-solid"
                                style={{
                                  padding: '8px 14px',
                                  fontSize: '0.82rem',
                                  fontWeight: 700,
                                  cursor: 'pointer',
                                  display: 'inline-flex',
                                  alignItems: 'center',
                                  gap: '6px'
                                }}
                              >
                                <FileText size={14} /> Download Payslip
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* TAB 5: SUPER ADMIN ACCESS CONTROL & SUB-ADMIN MANAGEMENT */}
          {activeTab === 'admins' && user?.role === 'super_admin' && (
            <div className="theme-admins">
              <div className="section-header-banner" style={{ background: 'linear-gradient(135deg, #FFFFFF 0%, #FFF1F2 100%)', border: '1px solid #FECDD3' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                  <div style={{ width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #E11D48 0%, #BE123C 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', boxShadow: '0 4px 12px rgba(225, 29, 72, 0.3)' }}>
                    <ShieldCheck size={24} />
                  </div>
                  <div>
                    <h2 style={{ fontSize: '1.65rem', fontWeight: 900, color: '#881337', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
                      Create & Authorize Sub-Admins
                    </h2>
                  </div>
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(360px, 1fr))', gap: '24px', marginBottom: '24px' }}>
                {/* Create Admin Form */}
                <div className="glass-panel" style={{ padding: '24px', border: '1px solid #C7D2FE' }}>
                  <h3 style={{ fontSize: '1.1rem', fontWeight: 700, color: '#4F46E5', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <Plus size={20} color="#4F46E5" /> Create Sub-Admin
                  </h3>

                  <form
                    onSubmit={async (e) => {
                      e.preventDefault();
                      const errs = {};
                      const nameErr = !newAdmin.name?.trim() ? 'Admin Name is required' : validateAlphabetField(newAdmin.name, 'Admin Name');
                      if (nameErr) errs.name = nameErr;
                      if (!newAdmin.username?.trim()) errs.username = 'Official Mail ID is required';
                      else {
                        const emailErr = validateOfficialEmailField(String(newAdmin.username).trim());
                        if (emailErr) errs.username = emailErr;
                      }
                      if (Object.keys(errs).length > 0) {
                        setNewAdminErrors(errs);
                        return;
                      }
                      try {
                        const res = await fetch(`${API_BASE}/admins`, {
                          method: 'POST',
                          headers: {
                            'Content-Type': 'application/json',
                            Authorization: `Bearer ${token}`
                          },
                          body: JSON.stringify({ ...newAdmin, name: newAdmin.name.trim(), username: newAdmin.username.trim() })
                        });
                        const data = await res.json();
                        if (res.ok) {
                          triggerNotify(`Sub-Admin '${newAdmin.name}' created with custom permissions!`);
                          setNewAdmin({ username: '', password: '', name: '', permissions: [] });
                          setNewAdminErrors({});
                          fetchAdmins();
                        } else {
                          alert(data.error);
                        }
                      } catch (err) {
                        console.error(err);
                      }
                    }}
                    style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}
                  >
                    <div>
                      <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Admin Full Name</label>
                      <input
                        type="text"
                        value={newAdmin.name}
                        onChange={(e) => {
                          const val = sanitizeAlphabetName(e.target.value);
                          setNewAdmin({ ...newAdmin, name: val });
                          setNewAdminErrors(prev => ({ ...prev, name: validateAlphabetField(val, 'Admin Name') }));
                        }}
                        required
                        placeholder="Alphabets only (e.g. Ramesh Patil)"
                        style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: newAdminErrors.name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem' }}
                      />
                      {newAdminErrors.name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{newAdminErrors.name}</div>}
                    </div>

                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Official Mail ID</label>
                        <input
                          type="text"
                          value={newAdmin.username}
                          onChange={(e) => {
                            const val = sanitizeOfficialEmail(e.target.value);
                            setNewAdmin({ ...newAdmin, username: val });
                            setNewAdminErrors(prev => ({
                              ...prev,
                              username: val ? validateOfficialEmailField(val) : 'Official Mail ID is required'
                            }));
                          }}
                          required
                          placeholder="e.g. ramesh12@gmail.com"
                          style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: newAdminErrors.username ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem' }}
                        />
                        {newAdminErrors.username && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{newAdminErrors.username}</div>}
                      </div>
                      <div>
                        <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Password</label>
                        <input
                          type="password"
                          value={newAdmin.password}
                          onChange={(e) => setNewAdmin({ ...newAdmin, password: e.target.value })}
                          required
                          placeholder="Set password"
                          style={{ width: '100%', padding: '10px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', color: '#0F172A', fontSize: '0.85rem' }}
                        />
                      </div>
                    </div>

                    <div>
                      <div style={{ marginBottom: '8px' }}>
                        <label style={{ fontSize: '0.75rem', fontWeight: 700, color: '#1E293B' }}>
                          Grant Access Permissions:
                        </label>
                      </div>

                      <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '8px' }}>
                        {customPermissions.map(perm => (
                          <label
                            key={perm.id}
                            style={{
                              display: 'flex',
                              alignItems: 'flex-start',
                              gap: '10px',
                              padding: '8px 12px',
                              background: newAdmin.permissions.includes(perm.id) ? '#EEF2FF' : '#F8FAFC',
                              border: newAdmin.permissions.includes(perm.id) ? '1px solid #818CF8' : '1px solid #CBD5E1',
                              borderRadius: '8px',
                              cursor: 'pointer'
                            }}
                          >
                            <input
                              type="checkbox"
                              checked={newAdmin.permissions.includes(perm.id)}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setNewAdmin({ ...newAdmin, permissions: [...newAdmin.permissions, perm.id] });
                                } else {
                                  setNewAdmin({ ...newAdmin, permissions: newAdmin.permissions.filter(p => p !== perm.id) });
                                }
                              }}
                              style={{ marginTop: '3px' }}
                            />
                            <div>
                              <div style={{ fontSize: '0.82rem', fontWeight: 700, color: '#0F172A' }}>{perm.label}</div>
                              <div style={{ fontSize: '0.72rem', color: '#64748B' }}>{perm.desc}</div>
                            </div>
                          </label>
                        ))}
                      </div>
                    </div>

                    <button
                      type="submit"
                      style={{
                        marginTop: '8px',
                        padding: '12px',
                        borderRadius: '8px',
                        background: 'linear-gradient(135deg, #4F46E5, #2563EB)',
                        color: '#FFFFFF',
                        fontWeight: 700,
                        border: 'none',
                        cursor: 'pointer',
                        boxShadow: '0 4px 12px rgba(79,70,229,0.25)'
                      }}
                    >
                      Authorize & Create Sub-Admin
                    </button>
                  </form>
                </div>

                {/* Sub-Admins Directory */}
                <div className="glass-panel" style={{ padding: '24px' }}>
                  <h3 style={{ fontSize: '1.1rem', fontWeight: 700, color: '#0F172A', marginBottom: '16px' }}>
                    Sub-Admins Directory
                  </h3>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '14px' }}>
                    {adminsList.map(adm => {
                      const cleanAdmPerms = normalizePermissions(adm.permissions || []);
                      return (
                      <div key={adm.id} style={{ padding: '16px', background: '#F8FAFC', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '8px' }}>
                          <div>
                            <div style={{ fontSize: '0.95rem', fontWeight: 700, color: '#0F172A' }}>{adm.name}</div>
                            <div style={{ fontSize: '0.75rem', color: '#64748B' }}>@{adm.username}</div>
                          </div>
                          <div style={{ display: 'flex', gap: '6px' }}>
                            <button
                              onClick={() => {
                                setEditingAdmin(adm);
                                setEditAdminForm({
                                  name: adm.name,
                                  username: adm.username,
                                  password: '',
                                  permissions: cleanAdmPerms
                                });
                              }}
                              style={{ background: '#EFF6FF', border: '1px solid #BFDBFE', color: '#1E40AF', padding: '5px 10px', borderRadius: '6px', cursor: 'pointer', fontSize: '0.75rem', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '4px' }}
                            >
                              <Edit2 size={13} /> Edit
                            </button>
                            <button
                              onClick={() => handleDeleteAdmin(adm)}
                              style={{ background: '#FFF1F2', border: '1px solid #FECDD3', color: '#BE123C', padding: '5px 8px', borderRadius: '6px', cursor: 'pointer', display: 'flex', alignItems: 'center' }}
                            >
                              <Trash2 size={13} />
                            </button>
                          </div>
                        </div>

                        <div style={{ fontSize: '0.75rem', color: '#475569', marginBottom: '6px', fontWeight: 700 }}>
                          Assigned Modules:
                        </div>
                        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                          {cleanAdmPerms.length === 0 ? (
                            <span style={{ fontSize: '0.72rem', color: '#94A3B8' }}>No modules assigned</span>
                          ) : cleanAdmPerms.map(p => {
                            const match = customPermissions.find(c => c.id === p);
                            return (
                              <span key={p} style={{ fontSize: '0.7rem', padding: '2px 8px', borderRadius: '4px', background: '#EEF2FF', border: '1px solid #C7D2FE', color: '#4338CA', fontWeight: 700 }}>
                                {match?.label || p}
                              </span>
                            );
                          })}
                        </div>
                      </div>
                    );})}
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* ================= ONBOARD NEW EMPLOYEE MODAL ================= */}
      {showOnboardingModal && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.65)', backdropFilter: 'blur(6px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-enter" style={{ width: '100%', maxWidth: '780px', maxHeight: '92vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '18px', boxShadow: '0 25px 60px rgba(15, 23, 42, 0.3)', display: 'flex', flexDirection: 'column' }}>
            
            {/* Modal Header */}
            <div style={{ padding: '22px 28px', background: 'linear-gradient(135deg, #0D9488 0%, #2563EB 100%)', color: '#FFFFFF', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTopLeftRadius: '17px', borderTopRightRadius: '17px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                <div style={{ width: '46px', height: '46px', borderRadius: '12px', background: 'rgba(255,255,255,0.2)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                  <Plus size={24} color="#FFFFFF" />
                </div>
                <div>
                  <h3 style={{ fontSize: '1.25rem', fontWeight: 800 }}>Onboard New Employee</h3>
                  <p style={{ fontSize: '0.8rem', color: '#E0F2FE' }}>Complete registration for attendance, biometric sync, PF/ESI, and payroll</p>
                </div>
              </div>

              <button
                onClick={() => setShowOnboardingModal(false)}
                style={{ background: 'rgba(255,255,255,0.15)', border: 'none', color: '#FFFFFF', width: '32px', height: '32px', borderRadius: '8px', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '1.1rem', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            {/* Step Tabs */}
            <div style={{ display: 'flex', borderBottom: '1px solid #E2E8F0', background: '#F8FAFC', padding: '0 28px' }}>
              <button
                type="button"
                onClick={() => setOnboardingTab('basic')}
                style={{
                  padding: '12px 18px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: onboardingTab === 'basic' ? '3px solid #0D9488' : '3px solid transparent',
                  color: onboardingTab === 'basic' ? '#0F766E' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  cursor: 'pointer'
                }}
              >
                1. Job & Salary
              </button>

              <button
                type="button"
                onClick={() => {
                  const order = ['basic', 'personal', 'statutory', 'bank'];
                  if (order.indexOf('personal') > order.indexOf(onboardingTab)) {
                    const errs = validateOnboardingTab(onboardingTab, onboardingData);
                    if (Object.keys(errs).length > 0) {
                      setOnboardingErrors(errs);
                      return;
                    }
                  }
                  setOnboardingErrors({});
                  setOnboardingTab('personal');
                }}
                style={{
                  padding: '12px 18px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: onboardingTab === 'personal' ? '3px solid #0D9488' : '3px solid transparent',
                  color: onboardingTab === 'personal' ? '#0F766E' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  cursor: 'pointer'
                }}
              >
                2. Personal & Contact
              </button>

              <button
                type="button"
                onClick={() => {
                  const order = ['basic', 'personal', 'statutory', 'bank'];
                  if (order.indexOf('statutory') > order.indexOf(onboardingTab)) {
                    const errs = {
                      ...validateOnboardingTab('basic', onboardingData),
                      ...(onboardingTab === 'personal' ? validateOnboardingTab('personal', onboardingData) : {})
                    };
                    if (Object.keys(errs).length > 0) {
                      setOnboardingErrors(errs);
                      return;
                    }
                  }
                  setOnboardingErrors({});
                  setOnboardingTab('statutory');
                }}
                style={{
                  padding: '12px 18px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: onboardingTab === 'statutory' ? '3px solid #0D9488' : '3px solid transparent',
                  color: onboardingTab === 'statutory' ? '#0F766E' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  cursor: 'pointer'
                }}
              >
                3. Statutory (PF / ESI / UAN)
              </button>

              <button
                type="button"
                onClick={() => {
                  const errs = {
                    ...validateOnboardingTab('basic', onboardingData),
                    ...validateOnboardingTab('personal', onboardingData),
                    ...validateOnboardingTab('statutory', onboardingData)
                  };
                  if (Object.keys(errs).length > 0) {
                    setOnboardingErrors(errs);
                    if (errs.name || errs.designation || errs.base_salary || errs.emp_code) setOnboardingTab('basic');
                    else if (errs.phone || errs.email || errs.blood_group || errs.emergency_phone || errs.emergency_relation || errs.address) setOnboardingTab('personal');
                    else setOnboardingTab('statutory');
                    return;
                  }
                  setOnboardingErrors({});
                  setOnboardingTab('bank');
                }}
                style={{
                  padding: '12px 18px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: onboardingTab === 'bank' ? '3px solid #0D9488' : '3px solid transparent',
                  color: onboardingTab === 'bank' ? '#0F766E' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.85rem',
                  cursor: 'pointer'
                }}
              >
                4. Bank Account
              </button>
            </div>

            {/* Form Fields Container */}
            <form
              onSubmit={async (e) => {
                e.preventDefault();
                const allErrs = validateOnboardingTab('all', onboardingData);
                if (Object.keys(allErrs).length > 0) {
                  setOnboardingErrors(allErrs);
                  if (allErrs.emp_code || allErrs.name || allErrs.designation || allErrs.base_salary) {
                    setOnboardingTab('basic');
                  } else if (allErrs.phone || allErrs.email || allErrs.blood_group || allErrs.emergency_phone || allErrs.emergency_relation || allErrs.address) {
                    setOnboardingTab('personal');
                  } else if (allErrs.pan_number || allErrs.aadhaar_number || allErrs.pf_number || allErrs.uan_number || allErrs.esi_number || allErrs.cl_balance) {
                    setOnboardingTab('statutory');
                  } else {
                    setOnboardingTab('bank');
                  }
                  return;
                }

                const combinedEmergency = onboardingData.emergency_phone
                  ? (onboardingData.emergency_relation?.trim()
                      ? `${onboardingData.emergency_phone} (${onboardingData.emergency_relation.trim()})`
                      : onboardingData.emergency_phone)
                  : '';

                const payload = {
                  ...onboardingData,
                  name: onboardingData.name.trim(),
                  designation: onboardingData.designation.trim(),
                  address: onboardingData.address.trim(),
                  bank_name: onboardingData.bank_name.trim(),
                  branch_name: onboardingData.branch_name.trim(),
                  emergency_contact: combinedEmergency
                };

                setOnboardingLoading(true);
                try {
                  const res = await fetch(`${API_BASE}/employees`, {
                    method: 'POST',
                    headers: {
                      'Content-Type': 'application/json',
                      Authorization: `Bearer ${token}`
                    },
                    body: JSON.stringify(payload)
                  });
                  const data = await res.json();
                  if (!res.ok) throw new Error(data.error || 'Failed to onboard employee');

                  triggerNotify(`Employee ${payload.name} (${payload.emp_code}) onboarded successfully!`);
                  setShowOnboardingModal(false);
                  await fetchEmployees();
                  await fetchDashboardOverview();
                  setSelectedEmp(payload.emp_code);
                } catch (err) {
                  alert(err.message);
                } finally {
                  setOnboardingLoading(false);
                }
              }}
              style={{ padding: '28px', display: 'flex', flexDirection: 'column', gap: '20px' }}
            >
              {/* TAB 1: BASIC JOB & SALARY */}
              {onboardingTab === 'basic' && (
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Employee Code *</label>
                    <input
                      type="text"
                      required
                      value={onboardingData.emp_code}
                      onChange={(e) => setOnboardingData({ ...onboardingData, emp_code: e.target.value.toUpperCase().replace(/[^A-Z0-9]/g, '') })}
                      placeholder="e.g. EMP109"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                    />
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Full Name *</label>
                    <input
                      type="text"
                      required
                      value={onboardingData.name}
                      onChange={(e) => {
                        const val = sanitizeAlphabetName(e.target.value);
                        const next = { ...onboardingData, name: val };
                        setOnboardingData(next);
                        setOnboardingErrors(prev => ({ ...prev, name: validateAlphabetField(val, 'Name') }));
                      }}
                      placeholder="Alphabets only"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 600 }}
                    />
                    {onboardingErrors.name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.name}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Department</label>
                    <select
                      value={onboardingData.department}
                      onChange={(e) => setOnboardingData({ ...onboardingData, department: e.target.value })}
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 600 }}
                    >
                      <option value="Offset Press & Production">Offset Press & Production</option>
                      <option value="Pre-Press & Platemaking">Pre-Press & Platemaking</option>
                      <option value="Post-Press & Binding">Post-Press & Binding</option>
                      <option value="Quality Control">Quality Control</option>
                      <option value="Press Maintenance">Press Maintenance</option>
                      <option value="Inventory & Raw Materials">Inventory & Raw Materials</option>
                      <option value="Packaging & Dispatch">Packaging & Dispatch</option>
                      <option value="HR & Operations">HR & Operations</option>
                    </select>
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Designation / Job Role</label>
                    <input
                      type="text"
                      value={onboardingData.designation}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^a-zA-Z0-9\s]/g, '').replace(/^\s+/, '');
                        setOnboardingData({ ...onboardingData, designation: val });
                        setOnboardingErrors(prev => ({ ...prev, designation: '' }));
                      }}
                      placeholder="Alphanumeric characters only"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.designation ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.designation && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.designation}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Fixed Base Salary (₹ / Month) *</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={6}
                      required
                      value={onboardingData.base_salary}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 6);
                        setOnboardingData({ ...onboardingData, base_salary: val });
                        setOnboardingErrors(prev => ({ ...prev, base_salary: !val || Number(val) <= 0 ? 'Enter 1 to 6 digits' : '' }));
                      }}
                      placeholder="Up to 6 digits (e.g. 24000)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.base_salary ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                    />
                    {onboardingErrors.base_salary && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.base_salary}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Date of Joining</label>
                    <input
                      type="date"
                      value={onboardingData.date_of_joining}
                      onChange={(e) => setOnboardingData({ ...onboardingData, date_of_joining: e.target.value })}
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                  </div>
                </div>
              )}

              {/* TAB 2: PERSONAL & CONTACT */}
              {onboardingTab === 'personal' && (
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Phone Number</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={10}
                      value={onboardingData.phone}
                      onChange={(e) => {
                        const val = sanitizePhoneDigits(e.target.value);
                        setOnboardingData({ ...onboardingData, phone: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          phone: validatePhoneField(val, 'Phone')
                        }));
                      }}
                      placeholder="10 digits starting with 6-9"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.phone ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.phone && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.phone}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Official Email</label>
                    <input
                      type="text"
                      value={onboardingData.email}
                      onChange={(e) => {
                        const val = sanitizeOfficialEmail(e.target.value);
                        setOnboardingData({ ...onboardingData, email: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          email: validateOfficialEmailField(val)
                        }));
                      }}
                      placeholder="e.g. karthik99@gmail.com"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.email ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.email && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.email}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Date of Birth</label>
                    <input
                      type="date"
                      value={onboardingData.dob}
                      onChange={(e) => setOnboardingData({ ...onboardingData, dob: e.target.value })}
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Gender</label>
                    <select
                      value={onboardingData.gender}
                      onChange={(e) => setOnboardingData({ ...onboardingData, gender: e.target.value })}
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    >
                      <option value="">-- Select Gender --</option>
                      <option value="Male">Male</option>
                      <option value="Female">Female</option>
                      <option value="Other">Other</option>
                    </select>
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Blood Group</label>
                    <input
                      type="text"
                      maxLength={3}
                      value={onboardingData.blood_group}
                      onChange={(e) => {
                        const raw = e.target.value.toUpperCase().replace(/[^A-Z+-]/g, '');
                        const letters = (raw.match(/^[A-Z]{0,2}/) || [''])[0];
                        const sign = raw.slice(letters.length).replace(/[^+-]/g, '').slice(0, 1);
                        const val = letters + sign;
                        setOnboardingData({ ...onboardingData, blood_group: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          blood_group: val && !/^[A-Za-z]{1,2}[+-]$/.test(val) ? 'Max 2 alphabets followed by + or - (e.g. A+, AB-)' : ''
                        }));
                      }}
                      placeholder="e.g. O+, B+, AB-"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.blood_group ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.blood_group && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.blood_group}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Emergency Contact Number</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={10}
                      value={onboardingData.emergency_phone}
                      onChange={(e) => {
                        const val = sanitizePhoneDigits(e.target.value);
                        setOnboardingData({ ...onboardingData, emergency_phone: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          emergency_phone: validatePhoneField(val, 'Emergency number')
                        }));
                      }}
                      placeholder="10 digits starting with 6-9"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.emergency_phone ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.emergency_phone && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.emergency_phone}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Emergency Contact Relation</label>
                    <input
                      type="text"
                      value={onboardingData.emergency_relation}
                      onChange={(e) => {
                        const val = sanitizeAlphabetName(e.target.value);
                        setOnboardingData({ ...onboardingData, emergency_relation: val });
                        setOnboardingErrors(prev => ({ ...prev, emergency_relation: validateAlphabetField(val, 'Relation') }));
                      }}
                      placeholder="Alphabets only (e.g. Father, Spouse)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.emergency_relation ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.emergency_relation && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.emergency_relation}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Residential Address</label>
                    <input
                      type="text"
                      value={onboardingData.address}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^a-zA-Z0-9\s]/g, '').replace(/^\s+/, '');
                        setOnboardingData({ ...onboardingData, address: val });
                        setOnboardingErrors(prev => ({ ...prev, address: '' }));
                      }}
                      placeholder="Alphanumeric only (no special characters)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.address ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.address && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.address}</div>}
                  </div>
                </div>
              )}

              {/* TAB 3: STATUTORY (PF, ESI, UAN, PAN) */}
              {onboardingTab === 'statutory' && (
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>PAN Number</label>
                    <input
                      type="text"
                      maxLength={10}
                      value={onboardingData.pan_number}
                      onChange={(e) => {
                        const val = sanitizePAN(e.target.value);
                        setOnboardingData({ ...onboardingData, pan_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          pan_number: val && !/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(val) ? 'Format: 5 uppercase letters, 4 digits, 1 uppercase letter' : ''
                        }));
                      }}
                      placeholder="e.g. ABCDE1234F"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.pan_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.pan_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.pan_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Aadhaar Number</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={12}
                      value={onboardingData.aadhaar_number}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 12);
                        setOnboardingData({ ...onboardingData, aadhaar_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          aadhaar_number: val && !/^\d{12}$/.test(val) ? 'Aadhaar must be exact 12 digits' : ''
                        }));
                      }}
                      placeholder="12 digits (numbers only)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.aadhaar_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.aadhaar_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.aadhaar_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>PF Account Number</label>
                    <input
                      type="text"
                      maxLength={26}
                      value={onboardingData.pf_number}
                      onChange={(e) => {
                        const val = sanitizePFNumber(e.target.value);
                        setOnboardingData({ ...onboardingData, pf_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          pf_number: val && !/^[A-Z]{2}\/[A-Z]{3}\/\d{7}\/\d{3}\/\d{7}$/.test(val) ? 'Format: XX/XXX/0000000/000/0000000 (e.g. MH/BAN/0000064/000/0000123)' : ''
                        }));
                      }}
                      placeholder="e.g. MH/BAN/0000064/000/0000123"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.pf_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.pf_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.pf_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>UAN (Universal Account Number)</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={12}
                      value={onboardingData.uan_number}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 12);
                        setOnboardingData({ ...onboardingData, uan_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          uan_number: val && !/^\d{12}$/.test(val) ? 'UAN must be exact 12 digits' : ''
                        }));
                      }}
                      placeholder="12 digits (numbers only)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.uan_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.uan_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.uan_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>ESI Insurance Number (10-Digit IP)</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={10}
                      value={onboardingData.esi_number}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 10);
                        setOnboardingData({ ...onboardingData, esi_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          esi_number: val && !/^\d{10}$/.test(val) ? 'ESIC Insurance Number must be exact 10 digits' : ''
                        }));
                      }}
                      placeholder="10-digit ESIC number"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.esi_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.esi_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.esi_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Annual CL Balance (Days)</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={2}
                      value={onboardingData.cl_balance}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 2);
                        setOnboardingData({ ...onboardingData, cl_balance: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          cl_balance: val && !/^\d{2}$/.test(val) ? 'CL Balance must be exact 2 digits (e.g. 12)' : ''
                        }));
                      }}
                      placeholder="Exact 2 digits (e.g. 12)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.cl_balance ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.cl_balance && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.cl_balance}</div>}
                  </div>
                </div>
              )}

              {/* TAB 4: BANK ACCOUNT */}
              {onboardingTab === 'bank' && (
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Bank Name</label>
                    <input
                      type="text"
                      value={onboardingData.bank_name}
                      onChange={(e) => {
                        const val = sanitizeAlphabetName(e.target.value);
                        setOnboardingData({ ...onboardingData, bank_name: val });
                        setOnboardingErrors(prev => ({ ...prev, bank_name: validateAlphabetField(val, 'Bank Name') }));
                      }}
                      placeholder="Alphabets only (e.g. State Bank of India)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.bank_name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.bank_name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.bank_name}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Account Number</label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={18}
                      value={onboardingData.account_number}
                      onChange={(e) => {
                        const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 18);
                        setOnboardingData({ ...onboardingData, account_number: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          account_number: val && !/^\d{9,18}$/.test(val) ? 'Account Number must be 9 to 18 digits' : ''
                        }));
                      }}
                      placeholder="9 to 18 digits"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.account_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.account_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.account_number}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>IFSC Code</label>
                    <input
                      type="text"
                      maxLength={11}
                      value={onboardingData.ifsc_code}
                      onChange={(e) => {
                        const val = sanitizeIFSC(e.target.value);
                        setOnboardingData({ ...onboardingData, ifsc_code: val });
                        setOnboardingErrors(prev => ({
                          ...prev,
                          ifsc_code: val && !/^[A-Z]{4}0[A-Z0-9]{6}$/.test(val) ? '11 chars: 4 letters + 0 + 6 alphanumeric (e.g. ABCD0123456)' : ''
                        }));
                      }}
                      placeholder="e.g. ABCD0123456"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.ifsc_code ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {onboardingErrors.ifsc_code && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.ifsc_code}</div>}
                  </div>

                  <div>
                    <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Branch Location</label>
                    <input
                      type="text"
                      value={onboardingData.branch_name}
                      onChange={(e) => {
                        const val = sanitizeAlphabetName(e.target.value);
                        setOnboardingData({ ...onboardingData, branch_name: val });
                        setOnboardingErrors(prev => ({ ...prev, branch_name: validateAlphabetField(val, 'Branch Location') }));
                      }}
                      placeholder="Alphabets only (e.g. Peenya Industrial Estate)"
                      style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: onboardingErrors.branch_name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                    />
                    {onboardingErrors.branch_name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{onboardingErrors.branch_name}</div>}
                  </div>
                </div>
              )}

              {/* Bottom Actions Bar */}
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #E2E8F0', paddingTop: '18px', marginTop: '10px' }}>
                <div style={{ display: 'flex', gap: '8px' }}>
                  {onboardingTab !== 'basic' && (
                    <button
                      type="button"
                      onClick={() => {
                        if (onboardingTab === 'personal') setOnboardingTab('basic');
                        else if (onboardingTab === 'statutory') setOnboardingTab('personal');
                        else if (onboardingTab === 'bank') setOnboardingTab('statutory');
                      }}
                      style={{ padding: '9px 16px', borderRadius: '8px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                    >
                      ← Previous
                    </button>
                  )}
                  {onboardingTab !== 'bank' && (
                    <button
                      type="button"
                      onClick={() => {
                        const stepErrs = validateOnboardingTab(onboardingTab, onboardingData);
                        if (Object.keys(stepErrs).length > 0) {
                          setOnboardingErrors(stepErrs);
                          return;
                        }
                        setOnboardingErrors({});
                        if (onboardingTab === 'basic') setOnboardingTab('personal');
                        else if (onboardingTab === 'personal') setOnboardingTab('statutory');
                        else if (onboardingTab === 'statutory') setOnboardingTab('bank');
                      }}
                      style={{ padding: '9px 18px', borderRadius: '8px', background: '#2563EB', border: 'none', color: '#FFFFFF', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px', boxShadow: '0 2px 8px rgba(37,99,235,0.25)' }}
                    >
                      Next Step →
                    </button>
                  )}
                </div>

                <div style={{ display: 'flex', gap: '10px' }}>
                  <button
                    type="button"
                    onClick={() => setShowOnboardingModal(false)}
                    style={{ padding: '9px 16px', borderRadius: '8px', background: '#FFF1F2', border: '1px solid #FECDD3', color: '#BE123C', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                  >
                    Cancel
                  </button>

                  {/* STRICT REQUIREMENT: Save & Onboard Employee ONLY appears on Step 4 (Bank Account) */}
                  {onboardingTab === 'bank' && (
                    <button
                      type="submit"
                      disabled={onboardingLoading}
                      style={{
                        padding: '10px 22px',
                        borderRadius: '8px',
                        background: 'linear-gradient(135deg, #059669, #2563EB)',
                        color: '#FFFFFF',
                        fontWeight: 800,
                        fontSize: '0.9rem',
                        border: 'none',
                        cursor: 'pointer',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px',
                        boxShadow: '0 4px 14px rgba(5,150,105,0.3)',
                        opacity: onboardingLoading ? 0.7 : 1
                      }}
                    >
                      {onboardingLoading ? <RefreshCw className="animate-spin" size={16} /> : <CheckCircle size={16} />}
                      {onboardingLoading ? 'Registering...' : 'Save & Onboard Employee'}
                    </button>
                  )}
                </div>
              </div>
            </form>

          </div>
        </div>
      )}

      {/* ================= 360-DEGREE EMPLOYEE PROFILE MODAL ================= */}
      {profileModalEmp && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.55)', backdropFilter: 'blur(4px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '820px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '14px', boxShadow: '0 20px 45px rgba(15, 23, 42, 0.18)', display: 'flex', flexDirection: 'column' }}>
            
            {/* Modal Top Header - Standardized Corporate Light Header */}
            <div style={{
              padding: '20px 24px',
              background: '#FFFFFF',
              borderBottom: '1px solid #E2E8F0',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              borderTopLeftRadius: '13px',
              borderTopRightRadius: '13px'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
                <div style={{
                  width: '48px',
                  height: '48px',
                  borderRadius: '10px',
                  background: '#EFF6FF',
                  color: '#1E40AF',
                  border: '1.5px solid #BFDBFE',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  fontSize: '1.2rem',
                  fontWeight: 800
                }}>
                  {profileModalEmp.name.charAt(0)}
                </div>
                <div>
                  <div style={{ fontSize: '1.25rem', fontWeight: 800, color: '#0F172A', letterSpacing: '-0.01em', lineHeight: 1.2 }}>
                    {profileModalEmp.name}
                  </div>
                  <div style={{ fontSize: '0.8rem', color: '#64748B', display: 'flex', gap: '8px', alignItems: 'center', marginTop: '4px' }}>
                    <span style={{ color: '#1E40AF', fontWeight: 700 }}>{profileModalEmp.emp_code}</span>
                    <span>•</span>
                    <span style={{ fontWeight: 600, color: '#334155' }}>{profileModalEmp.designation}</span>
                    <span>•</span>
                    <span>{profileModalEmp.department}</span>
                  </div>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <span className={`badge ${profileModalEmp.status === 'Active' ? 'badge-present' : 'badge-inactive'}`}>
                  {profileModalEmp.status || 'Active'}
                </span>
                <button
                  onClick={() => setProfileModalEmp(null)}
                  style={{
                    background: '#F1F5F9',
                    border: '1px solid #E2E8F0',
                    color: '#475569',
                    width: '32px',
                    height: '32px',
                    borderRadius: '8px',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    fontSize: '1rem',
                    fontWeight: 700,
                    transition: 'all 0.15s ease'
                  }}
                  onMouseEnter={(e) => { e.currentTarget.style.background = '#E2E8F0'; }}
                  onMouseLeave={(e) => { e.currentTarget.style.background = '#F1F5F9'; }}
                >
                  ✕
                </button>
              </div>
            </div>

            {/* Modal Nav Tabs */}
            <div style={{ display: 'flex', borderBottom: '1px solid #E2E8F0', background: '#F8FAFC', padding: '0 24px', gap: '8px' }}>
              <button
                onClick={() => setProfileModalTab('overview')}
                style={{
                  padding: '12px 14px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: profileModalTab === 'overview' ? '2.5px solid #1E40AF' : '2.5px solid transparent',
                  color: profileModalTab === 'overview' ? '#1E40AF' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.82rem',
                  cursor: 'pointer',
                  transition: 'all 0.15s ease'
                }}
              >
                Personal & Office Profile
              </button>

              {(user?.role === 'super_admin' || hasPerm('leave_cl_balance')) && (
              <button
                onClick={() => setProfileModalTab('cl_balance')}
                style={{
                  padding: '12px 14px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: profileModalTab === 'cl_balance' ? '2.5px solid #1E40AF' : '2.5px solid transparent',
                  color: profileModalTab === 'cl_balance' ? '#1E40AF' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.82rem',
                  cursor: 'pointer',
                  transition: 'all 0.15s ease'
                }}
              >
                Casual Leave (CL)
              </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('loans_advances')) && (
              <button
                onClick={() => setProfileModalTab('loans')}
                style={{
                  padding: '12px 14px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: profileModalTab === 'loans' ? '2.5px solid #1E40AF' : '2.5px solid transparent',
                  color: profileModalTab === 'loans' ? '#1E40AF' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.82rem',
                  cursor: 'pointer',
                  transition: 'all 0.15s ease'
                }}
              >
                Loans & Advances
              </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('pf_esi_calculating')) && (
              <button
                onClick={() => setProfileModalTab('pf_esi')}
                style={{
                  padding: '12px 14px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: profileModalTab === 'pf_esi' ? '2.5px solid #1E40AF' : '2.5px solid transparent',
                  color: profileModalTab === 'pf_esi' ? '#1E40AF' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.82rem',
                  cursor: 'pointer',
                  transition: 'all 0.15s ease'
                }}
              >
                Statutory (PF, ESI & UAN)
              </button>
              )}

              {(user?.role === 'super_admin' || hasPerm('monthly_deductions_payroll')) && (
              <button
                onClick={() => setProfileModalTab('bank')}
                style={{
                  padding: '12px 14px',
                  background: 'transparent',
                  border: 'none',
                  borderBottom: profileModalTab === 'bank' ? '2.5px solid #1E40AF' : '2.5px solid transparent',
                  color: profileModalTab === 'bank' ? '#1E40AF' : '#64748B',
                  fontWeight: 700,
                  fontSize: '0.82rem',
                  cursor: 'pointer',
                  transition: 'all 0.15s ease'
                }}
              >
                Bank & Salary Account
              </button>
              )}
            </div>

            {/* Tab Contents */}
            <div style={{ padding: '24px', flex: 1, background: '#FFFFFF' }}>
              {/* TAB 1: PERSONAL & OFFICE DETAILS */}
              {profileModalTab === 'overview' && (
                <div>
                  <div style={{ fontSize: '0.8rem', fontWeight: 800, color: '#475569', marginBottom: '14px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Standardized Employee Information
                  </div>
                  <div style={{
                    display: 'grid',
                    gridTemplateColumns: 'repeat(3, 1fr)',
                    gap: '12px',
                    fontSize: '0.82rem',
                    marginBottom: '16px'
                  }}>
                    {(user?.role === 'super_admin' || hasPerm('pf_esi_calculating') || hasPerm('monthly_deductions_payroll')) && (
                      <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                        <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>FIXED BASE SALARY</span>
                        <strong style={{ color: '#0F172A', fontSize: '1rem' }}>₹{profileModalEmp.base_salary?.toLocaleString('en-IN')}/-</strong>
                      </div>
                    )}

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>DATE OF JOINING</span>
                      <strong style={{ color: '#0F172A' }}>{profileModalEmp.date_of_joining || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>DATE OF BIRTH / GENDER</span>
                      <strong style={{ color: '#0F172A' }}>{profileModalEmp.dob || '—'}{profileModalEmp.gender ? ` (${profileModalEmp.gender})` : ''}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>BLOOD GROUP</span>
                      <strong style={{ color: '#DC2626' }}>{profileModalEmp.blood_group || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>MOBILE PHONE</span>
                      <strong style={{ color: '#0F172A' }}>{profileModalEmp.phone || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>OFFICIAL EMAIL</span>
                      <strong style={{ color: '#1E40AF' }}>{profileModalEmp.email || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>PAN NUMBER</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono' }}>{profileModalEmp.pan_number || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>AADHAAR VERIFIED</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono' }}>{profileModalEmp.aadhaar_number || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>EMPLOYMENT STATUS</span>
                      <strong style={{ color: profileModalEmp.status === 'Active' ? '#047857' : '#B91C1C' }}>{profileModalEmp.status || 'Active'}</strong>
                    </div>
                  </div>

                  <div style={{
                    display: 'grid',
                    gridTemplateColumns: '1fr 1fr',
                    gap: '12px',
                    fontSize: '0.82rem'
                  }}>
                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>EMERGENCY CONTACT & RELATION</span>
                      <strong style={{ color: '#0F172A' }}>{profileModalEmp.emergency_contact || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '12px 14px', borderRadius: '8px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.7rem', display: 'block', fontWeight: 600 }}>RESIDENTIAL ADDRESS</span>
                      <strong style={{ color: '#334155' }}>{profileModalEmp.address || '—'}</strong>
                    </div>
                  </div>
                </div>
              )}

              {/* TAB 2A: CASUAL LEAVE (CL) */}
              {profileModalTab === 'cl_balance' && (
                <div>
                  <h4 style={{ fontSize: '0.95rem', fontWeight: 800, color: '#0F172A', marginBottom: '14px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Casual Leave (CL) Quota & Balance
                  </h4>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '16px', marginBottom: '16px' }}>
                    <div style={{ background: '#ECFDF5', border: '1px solid #A7F3D0', padding: '18px', borderRadius: '10px' }}>
                      <span style={{ color: '#047857', fontSize: '0.72rem', fontWeight: 700, display: 'block' }}>MONTHLY CL QUOTA</span>
                      <div style={{ fontSize: '1.45rem', fontWeight: 800, color: '#047857', marginTop: '4px' }}>
                        {profileModalEmp.monthly_cl_quota ?? 1} Day / Month
                      </div>
                      <span style={{ color: '#065F46', fontSize: '0.75rem' }}>Leaves beyond monthly quota = LOP</span>
                    </div>

                    <div style={{ background: '#FFFBEB', border: '1px solid #FDE68A', padding: '18px', borderRadius: '10px' }}>
                      <span style={{ color: '#B45309', fontSize: '0.72rem', fontWeight: 700, display: 'block' }}>ANNUAL CL BALANCE</span>
                      <div style={{ fontSize: '1.45rem', fontWeight: 800, color: '#B45309', marginTop: '4px' }}>
                        {profileModalEmp.cl_balance ?? 12} Days Available
                      </div>
                      <span style={{ color: '#92400E', fontSize: '0.75rem' }}>Annual Quota: 12 Days</span>
                    </div>
                  </div>
                </div>
              )}

              {/* TAB 2B: LOANS & ADVANCES */}
              {profileModalTab === 'loans' && (
                <div>
                  <h4 style={{ fontSize: '0.95rem', fontWeight: 800, color: '#0F172A', marginBottom: '14px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Loans & Monthly Salary Deductions
                  </h4>

                  {loansList.filter(l => l.emp_code === profileModalEmp.emp_code).length === 0 ? (
                    <div style={{ padding: '24px', background: '#F8FAFC', borderRadius: '10px', border: '1px dashed #CBD5E1', color: '#64748B', fontSize: '0.88rem', textAlign: 'center' }}>
                      No loans or salary advances on record for {profileModalEmp.name}.
                    </div>
                  ) : (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                      {loansList.filter(l => l.emp_code === profileModalEmp.emp_code).map(loan => (
                        <div key={loan.id} style={{ background: '#F8FAFC', border: '1px solid #E2E8F0', padding: '16px 18px', borderRadius: '10px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
                          <div>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                              <strong style={{ color: '#0F172A', fontSize: '0.95rem' }}>{loan.loan_type}</strong>
                              <span className={loan.status === 'Active' ? 'badge badge-present' : 'badge badge-sunday'}>{loan.status}</span>
                            </div>
                            <div style={{ color: '#64748B', fontSize: '0.78rem', marginTop: '4px' }}>
                              Total: ₹{Number(loan.total_amount || 0).toLocaleString('en-IN')} • Start: {loan.start_month} • Tenure: {loan.tenure_months} Months
                            </div>
                            {loan.status === 'Closed' && (
                              <div style={{ color: '#059669', fontSize: '0.75rem', fontWeight: 700, marginTop: '3px' }}>
                                ✓ Loan Cleared — Deductions Stopped
                              </div>
                            )}
                          </div>
                          <div style={{ textAlign: 'right' }}>
                            <div style={{ color: loan.status === 'Active' ? '#BE123C' : '#64748B', fontWeight: 800, fontSize: '0.92rem' }}>
                              {loan.status === 'Active' ? `-₹${Number(loan.monthly_deduction || 0).toLocaleString('en-IN')}/mo` : '₹0/mo'}
                            </div>
                            <div style={{ color: loan.status === 'Active' ? '#D97706' : '#059669', fontSize: '0.78rem', fontWeight: 700, marginTop: '2px' }}>
                              Remaining: ₹{Number(loan.remaining_balance || 0).toLocaleString('en-IN')}
                            </div>
                            {loan.status === 'Active' && hasPerm('loans_advances') && (
                              <button
                                onClick={() => handleClearLoan(loan)}
                                style={{
                                  marginTop: '6px',
                                  padding: '4px 10px',
                                  background: '#EFF6FF',
                                  border: '1px solid #BFDBFE',
                                  color: '#0066CC',
                                  borderRadius: '6px',
                                  fontSize: '0.72rem',
                                  fontWeight: 700,
                                  cursor: 'pointer'
                                }}
                              >
                                Clear Full Loan
                              </button>
                            )}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {/* TAB 3: PF, ESI & STATUTORY COMPLIANCE */}
              {profileModalTab === 'pf_esi' && (
                <div>
                  <h4 style={{ fontSize: '0.95rem', fontWeight: 800, color: '#0F172A', marginBottom: '14px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Provident Fund (PF), ESI & Compliance
                  </h4>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: '16px', marginBottom: '20px' }}>
                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>PROVIDENT FUND (PF) NUMBER</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono', fontSize: '0.95rem' }}>{profileModalEmp.pf_number || '—'}</strong>
                      <span style={{ display: 'block', color: '#0D9488', fontSize: '0.75rem', marginTop: '6px', fontWeight: 600 }}>Monthly Deduction: 12% of Basic</span>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>UNIVERSAL ACCOUNT NUMBER (UAN)</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono', fontSize: '0.95rem' }}>{profileModalEmp.uan_number || '—'}</strong>
                      <span style={{ display: 'block', color: '#64748B', fontSize: '0.75rem', marginTop: '6px' }}>EPFO Portal Active</span>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>EMPLOYEE STATE INSURANCE (ESI)</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono', fontSize: '0.95rem' }}>{profileModalEmp.esi_number || '—'}</strong>
                      <span style={{ display: 'block', color: '#0D9488', fontSize: '0.75rem', marginTop: '6px', fontWeight: 600 }}>Statutory Health Coverage Active</span>
                    </div>
                  </div>
                </div>
              )}

              {/* TAB 4: BANK ACCOUNT & SALARY DISBURSEMENT */}
              {profileModalTab === 'bank' && (
                <div>
                  <h4 style={{ fontSize: '0.95rem', fontWeight: 800, color: '#0F172A', marginBottom: '14px', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Bank Account & Direct Salary Deposit
                  </h4>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: '16px', marginBottom: '20px' }}>
                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>BANK NAME</span>
                      <strong style={{ color: '#0F172A', fontSize: '1.05rem' }}>{profileModalEmp.bank_name || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>ACCOUNT NUMBER</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono', fontSize: '1.05rem' }}>{profileModalEmp.account_number || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>IFSC CODE</span>
                      <strong style={{ color: '#0F172A', fontFamily: 'JetBrains Mono', fontSize: '1.05rem' }}>{profileModalEmp.ifsc_code || '—'}</strong>
                    </div>

                    <div style={{ background: '#F8FAFC', padding: '16px', borderRadius: '10px', border: '1px solid #E2E8F0' }}>
                      <span style={{ color: '#64748B', fontSize: '0.72rem', display: 'block', fontWeight: 700 }}>BRANCH LOCATION</span>
                      <strong style={{ color: '#0F172A' }}>{profileModalEmp.branch_name || '—'}</strong>
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* Modal Bottom Actions */}
            <div style={{ padding: '18px 28px', background: '#F8FAFC', borderTop: '1px solid #E2E8F0', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottomLeftRadius: '17px', borderBottomRightRadius: '17px' }}>
              <div style={{ display: 'flex', gap: '8px' }}>
                {user?.role === 'super_admin' && (
                  <>
                    <button
                      onClick={() => {
                        setEditingEmp(profileModalEmp);
                        setEditFormData({ ...profileModalEmp });
                        setEditEmpErrors({});
                      }}
                      style={{ padding: '8px 14px', borderRadius: '8px', background: '#EFF6FF', border: '1px solid #BFDBFE', color: '#1E40AF', fontSize: '0.85rem', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                    >
                      <Edit2 size={15} /> Edit Employee
                    </button>

                    <button
                      onClick={() => handleToggleEmployeeStatus(profileModalEmp)}
                      className={profileModalEmp.status === 'Active' ? 'btn-amber-outline' : 'badge-present'}
                      style={{ padding: '8px 14px', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700, cursor: 'pointer' }}
                    >
                      {profileModalEmp.status === 'Active' ? 'Deactivate' : 'Activate'}
                    </button>

                    <button
                      onClick={() => handleDeleteEmployee(profileModalEmp)}
                      style={{ padding: '8px 14px', borderRadius: '8px', background: '#FFF1F2', border: '1px solid #FECDD3', color: '#BE123C', fontSize: '0.85rem', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                    >
                      <Trash2 size={15} /> Delete
                    </button>
                  </>
                )}
              </div>

              <div style={{ display: 'flex', gap: '10px' }}>
                {(user?.role === 'super_admin' || hasPerm('attendance_tracking') || hasPerm('breaks_lunch_tracking')) && (
                <button
                  onClick={() => {
                    setSelectedEmp(profileModalEmp.emp_code);
                    setActiveTab('attendance');
                    setProfileModalEmp(null);
                  }}
                  style={{ padding: '9px 16px', borderRadius: '8px', background: '#F8FAFC', border: '1px solid #CBD5E1', color: '#1E293B', fontSize: '0.85rem', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                >
                  <Clock size={16} color="#1E40AF" /> Biometric Punch Register
                </button>
                )}
                {hasAnyPerm(['monthly_deductions_payroll', 'pf_esi_calculating']) && (
                  <button
                    onClick={() => {
                      setSelectedEmp(profileModalEmp.emp_code);
                      setActiveTab('payroll');
                      setProfileModalEmp(null);
                    }}
                    className="btn-indigo-solid"
                    style={{ padding: '9px 16px', fontSize: '0.85rem', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                  >
                    <Percent size={16} /> Salary & Payroll Summary
                  </button>
                )}
              </div>
            </div>

          </div>
        </div>
      )}

      {/* ================= EDIT EMPLOYEE MODAL ================= */}
      {editingEmp && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.65)', backdropFilter: 'blur(6px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '720px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '20px', boxShadow: '0 25px 60px rgba(15, 23, 42, 0.3)', display: 'flex', flexDirection: 'column' }}>
            
            {/* Modal Header */}
            <div style={{ padding: '20px 26px', background: 'linear-gradient(135deg, #1E40AF 0%, #2563EB 100%)', color: '#FFFFFF', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTopLeftRadius: '19px', borderTopRightRadius: '19px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                <div style={{ width: '40px', height: '40px', borderRadius: '12px', background: 'rgba(255,255,255,0.2)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                  <Edit2 size={20} color="#FFFFFF" />
                </div>
                <div>
                  <h3 style={{ fontSize: '1.15rem', fontWeight: 800 }}>Edit Employee Records</h3>
                  <p style={{ fontSize: '0.78rem', opacity: 0.9 }}>{editingEmp.emp_code} • {editingEmp.name}</p>
                </div>
              </div>
              <button
                onClick={() => setEditingEmp(null)}
                style={{ background: 'rgba(255,255,255,0.15)', border: 'none', color: '#FFFFFF', width: '32px', height: '32px', borderRadius: '8px', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '1.1rem', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            {/* Edit Form */}
            <form onSubmit={handleUpdateEmployee} style={{ padding: '26px', display: 'flex', flexDirection: 'column', gap: '18px' }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Full Name *</label>
                  <input
                    type="text"
                    required
                    value={editFormData.name || ''}
                    onChange={(e) => {
                      const val = sanitizeAlphabetName(e.target.value);
                      setEditFormData({ ...editFormData, name: val });
                      setEditEmpErrors(prev => ({ ...prev, name: val.trim() ? validateAlphabetField(val, 'Name') : 'Full Name is required' }));
                    }}
                    placeholder="Alphabets only"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                  />
                  {editEmpErrors.name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.name}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Department</label>
                  <select
                    value={editFormData.department || 'General Operations'}
                    onChange={(e) => setEditFormData({ ...editFormData, department: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                  >
                    <option value="Operations & Assembly">Operations & Assembly</option>
                    <option value="Production & CNC">Production & CNC</option>
                    <option value="Quality Control">Quality Control</option>
                    <option value="Maintenance & Electrical">Maintenance & Electrical</option>
                    <option value="Packaging & Dispatch">Packaging & Dispatch</option>
                    <option value="Inventory & Stores">Inventory & Stores</option>
                    <option value="HR & Administration">HR & Administration</option>
                    <option value="Offset Press & Production">Offset Press & Production</option>
                    <option value="Pre-Press & Platemaking">Pre-Press & Platemaking</option>
                    <option value="Post-Press & Binding">Post-Press & Binding</option>
                    <option value="Press Maintenance">Press Maintenance</option>
                    <option value="Inventory & Raw Materials">Inventory & Raw Materials</option>
                    <option value="HR & Operations">HR & Operations</option>
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Designation / Job Title</label>
                  <input
                    type="text"
                    value={editFormData.designation || ''}
                    onChange={(e) => {
                      const val = e.target.value.replace(/[^a-zA-Z0-9\s]/g, '').replace(/^\s+/, '');
                      setEditFormData({ ...editFormData, designation: val });
                      setEditEmpErrors(prev => ({ ...prev, designation: '' }));
                    }}
                    placeholder="Alphanumeric characters only"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.designation ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                  />
                  {editEmpErrors.designation && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.designation}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Fixed Base Salary (₹) *</label>
                  <input
                    type="text"
                    inputMode="numeric"
                    maxLength={6}
                    required
                    value={editFormData.base_salary ?? ''}
                    onChange={(e) => {
                      const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 6);
                      setEditFormData({ ...editFormData, base_salary: val });
                      setEditEmpErrors(prev => ({ ...prev, base_salary: !val || Number(val) <= 0 ? 'Base Salary must be 1 to 6 digits only' : '' }));
                    }}
                    placeholder="Up to 6 digits"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.base_salary ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                  />
                  {editEmpErrors.base_salary && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.base_salary}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Phone Number</label>
                  <input
                    type="text"
                    inputMode="numeric"
                    maxLength={10}
                    value={editFormData.phone || ''}
                    onChange={(e) => {
                      const val = sanitizePhoneDigits(e.target.value);
                      setEditFormData({ ...editFormData, phone: val });
                      setEditEmpErrors(prev => ({ ...prev, phone: validatePhoneField(val, 'Phone') }));
                    }}
                    placeholder="10 digits starting with 6-9"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.phone ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                  />
                  {editEmpErrors.phone && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.phone}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Official Email</label>
                  <input
                    type="text"
                    value={editFormData.email || ''}
                    onChange={(e) => {
                      const val = sanitizeOfficialEmail(e.target.value);
                      setEditFormData({ ...editFormData, email: val });
                      setEditEmpErrors(prev => ({ ...prev, email: validateOfficialEmailField(val) }));
                    }}
                    placeholder="e.g. karthik99@gmail.com"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.email ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                  />
                  {editEmpErrors.email && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.email}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Casual Leave (CL) Balance (Days)</label>
                  <input
                    type="text"
                    inputMode="numeric"
                    maxLength={2}
                    value={editFormData.cl_balance ?? ''}
                    onChange={(e) => {
                      const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 2);
                      setEditFormData({ ...editFormData, cl_balance: val });
                      setEditEmpErrors(prev => ({ ...prev, cl_balance: val && !/^\d{2}$/.test(val) ? 'CL Balance must be exact 2 digits' : '' }));
                    }}
                    placeholder="Exact 2 digits (e.g. 12)"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.cl_balance ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                  />
                  {editEmpErrors.cl_balance && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.cl_balance}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Account Status</label>
                  <select
                    value={editFormData.status || 'Active'}
                    onChange={(e) => setEditFormData({ ...editFormData, status: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                  >
                    <option value="Active">Active</option>
                    <option value="Inactive">Inactive</option>
                  </select>
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>PAN Number</label>
                  <input
                    type="text"
                    maxLength={10}
                    value={editFormData.pan_number || ''}
                    onChange={(e) => {
                      const val = sanitizePAN(e.target.value);
                      setEditFormData({ ...editFormData, pan_number: val });
                      setEditEmpErrors(prev => ({ ...prev, pan_number: val && !/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(val) ? 'Format: ABCDE1234F (5 caps, 4 digits, 1 cap)' : '' }));
                    }}
                    placeholder="e.g. ABCDE1234F"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.pan_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                  />
                  {editEmpErrors.pan_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.pan_number}</div>}
                </div>

                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Bank Name & Account No.</label>
                  <input
                    type="text"
                    inputMode="numeric"
                    maxLength={18}
                    value={editFormData.account_number || ''}
                    onChange={(e) => {
                      const val = e.target.value.replace(/[^0-9]/g, '').slice(0, 18);
                      setEditFormData({ ...editFormData, account_number: val });
                      setEditEmpErrors(prev => ({ ...prev, account_number: val && !/^\d{9,18}$/.test(val) ? 'Account Number must be 9 to 18 digits' : '' }));
                    }}
                    placeholder="9 to 18 digits"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editEmpErrors.account_number ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontFamily: 'JetBrains Mono' }}
                  />
                  {editEmpErrors.account_number && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editEmpErrors.account_number}</div>}
                </div>
              </div>

              {/* Bottom Actions */}
              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px', borderTop: '1px solid #E2E8F0', paddingTop: '16px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => { setEditingEmp(null); setEditEmpErrors({}); }}
                  style={{ padding: '10px 18px', borderRadius: '8px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={isUpdatingEmp}
                  style={{
                    padding: '10px 22px',
                    borderRadius: '8px',
                    background: 'linear-gradient(135deg, #2563EB, #1D4ED8)',
                    color: '#FFFFFF',
                    fontWeight: 800,
                    fontSize: '0.9rem',
                    border: 'none',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '8px',
                    boxShadow: '0 4px 12px rgba(37,99,235,0.3)',
                    opacity: isUpdatingEmp ? 0.7 : 1
                  }}
                >
                  {isUpdatingEmp ? <RefreshCw className="animate-spin" size={16} /> : <CheckCircle size={16} />}
                  {isUpdatingEmp ? 'Saving...' : 'Save Changes'}
                </button>
              </div>
            </form>

          </div>
        </div>
      )}

      {/* ================= OVERVIEW DRILLDOWN MODAL (TOTAL EMPLOYEES & PRESENT TODAY) ================= */}
      {overviewDrilldownModal && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.65)', backdropFilter: 'blur(6px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '720px', maxHeight: '88vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD7E3', borderRadius: '18px', boxShadow: '0 25px 60px rgba(15, 23, 42, 0.25)', display: 'flex', flexDirection: 'column' }}>
            {/* Header */}
            <div style={{
              padding: '20px 24px',
              background: overviewDrilldownModal === 'total_employees' ? 'linear-gradient(135deg, #07549A 0%, #0874BD 100%)' : 'linear-gradient(135deg, #166534 0%, #39B54A 100%)',
              color: '#FFFFFF',
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              borderTopLeftRadius: '17px',
              borderTopRightRadius: '17px'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                {overviewDrilldownModal === 'total_employees' ? <Users size={24} color="#FFFFFF" /> : <Clock size={24} color="#FFFFFF" />}
                <div>
                  <h3 style={{ fontSize: '1.2rem', fontWeight: 800 }}>
                    {overviewDrilldownModal === 'total_employees' ? 'Current & Existing Employee Roster' : `Employees Present Today (${dashboardOverview?.snapshot_date || 'Today'})`}
                  </h3>
                  <p style={{ fontSize: '0.8rem', opacity: 0.9 }}>
                    {overviewDrilldownModal === 'total_employees' ? `${employees.length} total staff records registered in Guptha Offset Printers` : `${dashboardOverview?.recent_attendance?.filter(r => r.status === 'Present' || r.status === 'Half Day').length || 0} employees verified present on current day`}
                  </p>
                </div>
              </div>

              <button
                onClick={() => setOverviewDrilldownModal(null)}
                style={{ background: 'rgba(255,255,255,0.2)', border: 'none', color: '#FFFFFF', width: '32px', height: '32px', borderRadius: '8px', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '1.1rem', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            {/* Content List */}
            <div style={{ padding: '20px 24px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
              {overviewDrilldownModal === 'total_employees' && (
                employees.map(emp => (
                  <div
                    key={emp.emp_code}
                    onClick={() => {
                      setSelectedEmp(emp.emp_code);
                      setOverviewDrilldownModal(null);
                      setProfileModalEmp(emp);
                      setProfileModalTab('overview');
                    }}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      padding: '12px 16px',
                      background: '#F8FAFC',
                      borderRadius: '10px',
                      border: '1px solid #E2EAF2',
                      cursor: 'pointer',
                      transition: 'all 0.15s ease'
                    }}
                    onMouseEnter={(e) => { e.currentTarget.style.background = '#EFF6FF'; e.currentTarget.style.borderColor = '#93C5FD'; }}
                    onMouseLeave={(e) => { e.currentTarget.style.background = '#F8FAFC'; e.currentTarget.style.borderColor = '#E2EAF2'; }}
                  >
                    <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                      <div style={{ width: '40px', height: '40px', borderRadius: '8px', background: '#EBF5FC', color: '#0874BD', display: 'flex', alignItems: 'center', justifyContent: 'center', fontWeight: 800 }}>
                        {emp.name.charAt(0)}
                      </div>
                      <div>
                        <div style={{ fontWeight: 800, color: '#172B45', fontSize: '0.94rem' }}>{emp.name}</div>
                        <div style={{ fontSize: '0.78rem', color: '#68788D' }}>
                          <span style={{ fontFamily: 'JetBrains Mono', color: '#0874BD', fontWeight: 700 }}>{emp.emp_code}</span>
                          <span style={{ margin: '0 6px', color: '#CBD7E3' }}>•</span>
                          <span>{emp.designation}</span>
                          <span style={{ margin: '0 6px', color: '#CBD7E3' }}>•</span>
                          <span>{emp.department}</span>
                        </div>
                      </div>
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <span className={`badge ${emp.status === 'Active' ? 'badge-present' : 'badge-inactive'}`}>
                        {emp.status || 'Active'}
                      </span>
                      <ChevronRight size={16} color="#68788D" />
                    </div>
                  </div>
                ))
              )}

              {overviewDrilldownModal === 'present_today' && (
                (dashboardOverview?.recent_attendance?.filter(r => r.status === 'Present' || r.status === 'Half Day') || []).length === 0 ? (
                  <div style={{ padding: '24px', textAlign: 'center', color: '#68788D' }}>
                    No employees recorded present for this date.
                  </div>
                ) : (
                  (dashboardOverview?.recent_attendance?.filter(r => r.status === 'Present' || r.status === 'Half Day') || []).map(row => (
                    <div
                      key={row.emp_code}
                      onClick={() => {
                        setSelectedEmp(row.emp_code);
                        setOverviewDrilldownModal(null);
                        setActiveTab('attendance');
                      }}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        padding: '12px 16px',
                        background: '#F0FDF4',
                        borderRadius: '10px',
                        border: '1px solid #BBF7D0',
                        cursor: 'pointer',
                        transition: 'all 0.15s ease'
                      }}
                      onMouseEnter={(e) => { e.currentTarget.style.background = '#DCFCE7'; }}
                      onMouseLeave={(e) => { e.currentTarget.style.background = '#F0FDF4'; }}
                    >
                      <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                        <div style={{ width: '40px', height: '40px', borderRadius: '8px', background: '#39B54A', color: '#FFFFFF', display: 'flex', alignItems: 'center', justifyContent: 'center', fontWeight: 800 }}>
                          {row.name.charAt(0)}
                        </div>
                        <div>
                          <div style={{ fontWeight: 800, color: '#166534', fontSize: '0.94rem' }}>{row.name}</div>
                          <div style={{ fontSize: '0.78rem', color: '#15803D' }}>
                            <span style={{ fontFamily: 'JetBrains Mono', fontWeight: 800 }}>{row.emp_code}</span>
                            <span style={{ margin: '0 6px' }}>•</span>
                            <span>{row.designation}</span>
                            <span style={{ margin: '0 6px' }}>•</span>
                            <span>{row.department}</span>
                          </div>
                        </div>
                      </div>

                      <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                        <div style={{ textAlign: 'right' }}>
                          <span style={{ display: 'block', fontSize: '0.7rem', color: '#15803D', fontWeight: 700, textTransform: 'uppercase' }}>Punch In</span>
                          <span style={{ fontFamily: 'JetBrains Mono', fontWeight: 800, color: '#166534', fontSize: '0.88rem' }}>{row.punch_in || '09:00'}</span>
                        </div>
                        <span style={{ padding: '3px 10px', borderRadius: '12px', background: '#DCFCE7', color: '#15803D', fontWeight: 800, fontSize: '0.75rem', border: '1px solid #86EFAC' }}>
                          ✓ Present
                        </span>
                        <ChevronRight size={16} color="#15803D" />
                      </div>
                    </div>
                  ))
                )
              )}
            </div>

            {/* Footer */}
            <div style={{ padding: '14px 24px', background: '#F8FAFC', borderTop: '1px solid #E2EAF2', display: 'flex', justifyContent: 'flex-end' }}>
              <button
                onClick={() => setOverviewDrilldownModal(null)}
                style={{
                  padding: '8px 18px',
                  borderRadius: '8px',
                  background: '#F1F5F9',
                  border: '1px solid #CBD5E1',
                  color: '#475569',
                  fontWeight: 700,
                  fontSize: '0.84rem',
                  cursor: 'pointer'
                }}
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ================= EDIT SUB-ADMIN MODAL ================= */}
      {editingAdmin && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.65)', backdropFilter: 'blur(6px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '620px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '18px', boxShadow: '0 25px 60px rgba(15, 23, 42, 0.25)', display: 'flex', flexDirection: 'column' }}>
            {/* Modal Header */}
            <div style={{ padding: '20px 24px', background: 'linear-gradient(135deg, #07549A 0%, #0874BD 100%)', color: '#FFFFFF', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTopLeftRadius: '17px', borderTopRightRadius: '17px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <ShieldCheck size={22} color="#FFFFFF" />
                <div>
                  <h3 style={{ fontSize: '1.15rem', fontWeight: 800 }}>Edit Sub-Admin Permissions</h3>
                  <p style={{ fontSize: '0.78rem', opacity: 0.9 }}>@{editingAdmin.username}</p>
                </div>
              </div>
              <button
                onClick={() => { setEditingAdmin(null); setEditAdminErrors({}); }}
                style={{ background: 'rgba(255,255,255,0.2)', border: 'none', color: '#FFFFFF', width: '32px', height: '32px', borderRadius: '8px', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '1.1rem', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            {/* Modal Form */}
            <form onSubmit={handleUpdateAdmin} style={{ padding: '24px', display: 'flex', flexDirection: 'column', gap: '16px' }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Full Name</label>
                  <input
                    type="text"
                    required
                    value={editAdminForm.name}
                    onChange={(e) => {
                      const val = sanitizeAlphabetName(e.target.value);
                      setEditAdminForm({ ...editAdminForm, name: val });
                      setEditAdminErrors(prev => ({ ...prev, name: val.trim() ? validateAlphabetField(val, 'Admin Name') : 'Admin Name is required' }));
                    }}
                    placeholder="Alphabets only"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editAdminErrors.name ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700 }}
                  />
                  {editAdminErrors.name && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editAdminErrors.name}</div>}
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Official Mail ID</label>
                  <input
                    type="text"
                    required
                    value={editAdminForm.username}
                    onChange={(e) => {
                      const val = sanitizeOfficialEmail(e.target.value);
                      setEditAdminForm({ ...editAdminForm, username: val });
                      setEditAdminErrors(prev => ({ ...prev, username: val ? validateOfficialEmailField(val) : 'Official Mail ID is required' }));
                    }}
                    placeholder="e.g. ramesh12@gmail.com"
                    style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: editAdminErrors.username ? '1px solid #EF4444' : '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem', fontWeight: 700, color: '#0066CC' }}
                  />
                  {editAdminErrors.username && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{editAdminErrors.username}</div>}
                </div>
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#334155', marginBottom: '6px' }}>Update Password (Leave blank to keep unchanged)</label>
                <input
                  type="password"
                  placeholder="Enter new password (optional)"
                  value={editAdminForm.password}
                  onChange={(e) => setEditAdminForm({ ...editAdminForm, password: e.target.value })}
                  style={{ width: '100%', padding: '10px 12px', background: '#F8FAFC', border: '1px solid #CBD5E1', borderRadius: '8px', fontSize: '0.85rem' }}
                />
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#1E40AF', marginBottom: '8px' }}>
                  Assigned Modules:
                </label>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '8px', maxHeight: '280px', overflowY: 'auto' }}>
                  {customPermissions.map(perm => {
                    const isChecked = editAdminForm.permissions.includes(perm.id);
                    return (
                      <label
                        key={perm.id}
                        style={{
                          display: 'flex',
                          alignItems: 'flex-start',
                          gap: '10px',
                          padding: '8px 12px',
                          background: isChecked ? '#EFF6FF' : '#F8FAFC',
                          border: isChecked ? '1px solid #93C5FD' : '1px solid #E2E8F0',
                          borderRadius: '8px',
                          cursor: 'pointer'
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={(e) => {
                            if (e.target.checked) {
                              setEditAdminForm({ ...editAdminForm, permissions: [...editAdminForm.permissions, perm.id] });
                            } else {
                              setEditAdminForm({ ...editAdminForm, permissions: editAdminForm.permissions.filter(p => p !== perm.id) });
                            }
                          }}
                          style={{ marginTop: '3px' }}
                        />
                        <div>
                          <div style={{ fontSize: '0.82rem', fontWeight: 700, color: '#0F172A' }}>{perm.label}</div>
                          <div style={{ fontSize: '0.72rem', color: '#64748B' }}>{perm.desc}</div>
                        </div>
                      </label>
                    );
                  })}
                </div>
              </div>

              {/* Bottom Actions */}
              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', borderTop: '1px solid #E2E8F0', paddingTop: '16px', marginTop: '6px' }}>
                <button
                  type="button"
                  onClick={() => setEditingAdmin(null)}
                  style={{ padding: '9px 16px', borderRadius: '8px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.85rem', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={isUpdatingAdmin}
                  style={{
                    padding: '9px 20px',
                    borderRadius: '8px',
                    background: '#2563EB',
                    color: '#FFFFFF',
                    fontWeight: 700,
                    fontSize: '0.85rem',
                    border: 'none',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  {isUpdatingAdmin ? <RefreshCw className="animate-spin" size={15} /> : <CheckCircle size={15} />}
                  {isUpdatingAdmin ? 'Updating...' : 'Save Permissions'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ================= STANDARDIZED CONFIRMATION / POPUP DIALOG ================= */}
      {confirmDialog && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.65)', backdropFilter: 'blur(5px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 11000, padding: '20px' }}>
          <div className="modal-animate-in" style={{ width: '100%', maxWidth: '460px', background: '#FFFFFF', borderRadius: '18px', border: '1px solid #E2E8F0', boxShadow: '0 25px 60px rgba(15, 23, 42, 0.25)', overflow: 'hidden' }}>
            <div style={{ padding: '24px 28px', borderBottom: '1px solid #F1F5F9' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '12px' }}>
                <div style={{
                  width: '44px',
                  height: '44px',
                  borderRadius: '12px',
                  background: confirmDialog.confirmStyle === 'danger' ? '#FEE2E2' : confirmDialog.confirmStyle === 'warning' ? '#FEF3C7' : '#EFF6FF',
                  color: confirmDialog.confirmStyle === 'danger' ? '#DC2626' : confirmDialog.confirmStyle === 'warning' ? '#D97706' : '#2563EB',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  flexShrink: 0
                }}>
                  {confirmDialog.confirmStyle === 'danger' ? <AlertTriangle size={24} /> : confirmDialog.confirmStyle === 'warning' ? <AlertTriangle size={24} /> : <CheckCircle size={24} />}
                </div>
                <div>
                  <h3 style={{ fontSize: '1.15rem', fontWeight: 800, color: '#0F172A' }}>{confirmDialog.title}</h3>
                  <div style={{ fontSize: '0.75rem', color: '#64748B', fontWeight: 600 }}>System Confirmation</div>
                </div>
              </div>
              <p style={{ fontSize: '0.88rem', color: '#334155', lineHeight: '1.5' }}>
                {confirmDialog.message}
              </p>
            </div>

            <div style={{ padding: '16px 24px', background: '#F8FAFC', display: 'flex', justifyContent: 'flex-end', gap: '10px' }}>
              {!confirmDialog.isAlert && (
                <button
                  type="button"
                  onClick={() => setConfirmDialog(null)}
                  style={{
                    padding: '9px 18px',
                    borderRadius: '8px',
                    background: '#FFFFFF',
                    border: '1px solid #CBD5E1',
                    color: '#475569',
                    fontSize: '0.85rem',
                    fontWeight: 700,
                    cursor: 'pointer'
                  }}
                >
                  Cancel
                </button>
              )}
              <button
                type="button"
                onClick={() => {
                  const action = confirmDialog.onConfirm;
                  setConfirmDialog(null);
                  if (typeof action === 'function') action();
                }}
                style={{
                  padding: '9px 20px',
                  borderRadius: '8px',
                  background: confirmDialog.confirmStyle === 'danger' ? '#DC2626' : confirmDialog.confirmStyle === 'warning' ? '#D97706' : '#2563EB',
                  color: '#FFFFFF',
                  fontSize: '0.85rem',
                  fontWeight: 800,
                  border: 'none',
                  cursor: 'pointer',
                  boxShadow: '0 2px 8px rgba(0,0,0,0.1)'
                }}
              >
                {confirmDialog.confirmLabel || 'Confirm'}
              </button>
            </div>
          </div>
        </div>
      )}
      {/* ================= ADD/EDIT COMPANY HOLIDAY MODAL (SUPER ADMIN ONLY) ================= */}
      {holidayModal && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.55)', backdropFilter: 'blur(4px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '540px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '14px', boxShadow: '0 20px 45px rgba(15, 23, 42, 0.2)' }}>
            <div style={{ padding: '18px 22px', borderBottom: '1px solid #E2E8F0', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                <Calendar size={20} color="#1E40AF" />
                <h3 style={{ fontSize: '1.1rem', fontWeight: 800, color: '#0F172A' }}>Corporate Holiday Calendar</h3>
              </div>
              <button
                onClick={() => { setHolidayModal(false); setHolidayErrors({}); }}
                style={{ background: '#F1F5F9', border: '1px solid #E2E8F0', color: '#475569', width: '28px', height: '28px', borderRadius: '6px', cursor: 'pointer', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            <form onSubmit={handleSaveHoliday} style={{ padding: '22px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
              <div>
                <label style={{ display: 'block', fontSize: '0.78rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Holiday Date *</label>
                <input
                  type="date"
                  required
                  value={newHoliday.date}
                  onChange={(e) => {
                    setNewHoliday({ ...newHoliday, date: e.target.value });
                    setHolidayErrors(prev => ({ ...prev, date: e.target.value ? '' : 'Holiday Date is required' }));
                  }}
                  style={{ width: '100%', padding: '9px 12px', borderRadius: '7px', border: holidayErrors.date ? '1px solid #EF4444' : '1px solid #CBD5E1', fontSize: '0.85rem' }}
                />
                {holidayErrors.date && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{holidayErrors.date}</div>}
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.78rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Holiday Title / Name *</label>
                <input
                  type="text"
                  required
                  placeholder="Alphabets only (e.g. Karnataka Rajyotsava)"
                  value={newHoliday.title}
                  onChange={(e) => {
                    const val = sanitizeAlphabetName(e.target.value);
                    setNewHoliday({ ...newHoliday, title: val });
                    setHolidayErrors(prev => ({ ...prev, title: val.trim() ? validateAlphabetField(val, 'Holiday Title') : 'Holiday Title is required' }));
                  }}
                  style={{ width: '100%', padding: '9px 12px', borderRadius: '7px', border: holidayErrors.title ? '1px solid #EF4444' : '1px solid #CBD5E1', fontSize: '0.85rem' }}
                />
                {holidayErrors.title && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{holidayErrors.title}</div>}
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.78rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Classification Type</label>
                <select
                  value={newHoliday.type}
                  onChange={(e) => setNewHoliday({ ...newHoliday, type: e.target.value })}
                  style={{ width: '100%', padding: '9px 12px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.85rem' }}
                >
                  <option value="National Gazetted">National Gazetted Holiday</option>
                  <option value="State Gazetted">State Gazetted Holiday</option>
                  <option value="Company Holiday">Corporate Declared Holiday</option>
                  <option value="Optional / Restricted">Optional / Restricted Leave</option>
                </select>
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.78rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Description / Reason</label>
                <input
                  type="text"
                  placeholder="Alphanumeric only (no special characters)"
                  value={newHoliday.description}
                  onChange={(e) => {
                    const val = sanitizeAlnumNoSpecial(e.target.value);
                    setNewHoliday({ ...newHoliday, description: val });
                    setHolidayErrors(prev => ({ ...prev, description: '' }));
                  }}
                  style={{ width: '100%', padding: '9px 12px', borderRadius: '7px', border: holidayErrors.description ? '1px solid #EF4444' : '1px solid #CBD5E1', fontSize: '0.85rem' }}
                />
                {holidayErrors.description && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{holidayErrors.description}</div>}
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => { setHolidayModal(false); setHolidayErrors({}); }}
                  style={{ padding: '8px 16px', borderRadius: '7px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.82rem', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="btn-indigo-solid"
                  style={{ padding: '8px 18px', fontSize: '0.82rem', fontWeight: 700, cursor: 'pointer' }}
                >
                  Save to Calendar
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ================= MANUAL BIOMETRIC PUNCH & ATTENDANCE ADJUSTMENT MODAL ================= */}
      {attendanceAdjustmentModal && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(15, 23, 42, 0.55)', backdropFilter: 'blur(4px)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000, padding: '20px' }}>
          <div className="glass-panel modal-animate-in" style={{ width: '100%', maxWidth: '580px', maxHeight: '90vh', overflowY: 'auto', background: '#FFFFFF', border: '1px solid #CBD5E1', borderRadius: '14px', boxShadow: '0 20px 45px rgba(15, 23, 42, 0.2)' }}>
            <div style={{ padding: '18px 22px', borderBottom: '1px solid #E2E8F0', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ fontSize: '1.1rem', fontWeight: 800, color: '#0F172A' }}>Adjust Daily Biometric Record</h3>
                <p style={{ fontSize: '0.78rem', color: '#64748B' }}>
                  {attendanceAdjustmentModal.emp_name} ({attendanceAdjustmentModal.emp_code}) • {attendanceAdjustmentModal.date} ({attendanceAdjustmentModal.day_name})
                </p>
              </div>
              <button
                onClick={() => setAttendanceAdjustmentModal(null)}
                style={{ background: '#F1F5F9', border: '1px solid #E2E8F0', color: '#475569', width: '28px', height: '28px', borderRadius: '6px', cursor: 'pointer', fontWeight: 700 }}
              >
                ✕
              </button>
            </div>

            <form onSubmit={handleSaveAttendanceAdjustment} style={{ padding: '22px', display: 'flex', flexDirection: 'column', gap: '14px' }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Punch In Time</label>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <input
                      type="time"
                      step="1"
                      value={to24HourTime(attendanceAdjustmentModal.in_time)}
                      onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, in_time: to12HourAmPm(e.target.value) })}
                      style={{ flex: 1, padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {attendanceAdjustmentModal.in_time && (
                      <button
                        type="button"
                        title="Clear Punch In Time"
                        onClick={() => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, in_time: '' })}
                        style={{ padding: '7px 9px', borderRadius: '7px', border: '1px solid #E2E8F0', background: '#F8FAFC', color: '#64748B', fontSize: '0.75rem', fontWeight: 700, cursor: 'pointer' }}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Punch Out Time</label>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <input
                      type="time"
                      step="1"
                      value={to24HourTime(attendanceAdjustmentModal.out_time)}
                      onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, out_time: to12HourAmPm(e.target.value) })}
                      style={{ flex: 1, padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {attendanceAdjustmentModal.out_time && (
                      <button
                        type="button"
                        title="Clear Punch Out Time"
                        onClick={() => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, out_time: '' })}
                        style={{ padding: '7px 9px', borderRadius: '7px', border: '1px solid #E2E8F0', background: '#F8FAFC', color: '#64748B', fontSize: '0.75rem', fontWeight: 700, cursor: 'pointer' }}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Lunch Out Time</label>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <input
                      type="time"
                      step="1"
                      value={to24HourTime(attendanceAdjustmentModal.lunch_out)}
                      onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, lunch_out: to12HourAmPm(e.target.value) })}
                      style={{ flex: 1, padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {attendanceAdjustmentModal.lunch_out && (
                      <button
                        type="button"
                        title="Clear Lunch Out Time"
                        onClick={() => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, lunch_out: '' })}
                        style={{ padding: '7px 9px', borderRadius: '7px', border: '1px solid #E2E8F0', background: '#F8FAFC', color: '#64748B', fontSize: '0.75rem', fontWeight: 700, cursor: 'pointer' }}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Lunch In Time</label>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <input
                      type="time"
                      step="1"
                      value={to24HourTime(attendanceAdjustmentModal.lunch_in)}
                      onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, lunch_in: to12HourAmPm(e.target.value) })}
                      style={{ flex: 1, padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem', fontFamily: 'JetBrains Mono' }}
                    />
                    {attendanceAdjustmentModal.lunch_in && (
                      <button
                        type="button"
                        title="Clear Lunch In Time"
                        onClick={() => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, lunch_in: '' })}
                        style={{ padding: '7px 9px', borderRadius: '7px', border: '1px solid #E2E8F0', background: '#F8FAFC', color: '#64748B', fontSize: '0.75rem', fontWeight: 700, cursor: 'pointer' }}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '10px' }}>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>OT Hours</label>
                  <input
                    type="number"
                    step="0.5"
                    min="0"
                    max="10"
                    value={attendanceAdjustmentModal.ot_hours || 0}
                    onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, ot_hours: e.target.value })}
                    style={{ width: '100%', padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Less Duty (Hrs)</label>
                  <input
                    type="number"
                    step="0.5"
                    min="0"
                    max="10"
                    value={attendanceAdjustmentModal.less_duty_hours || 0}
                    onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, less_duty_hours: e.target.value })}
                    style={{ width: '100%', padding: '8px 10px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem' }}
                  />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Status</label>
                  <select
                    value={attendanceAdjustmentModal.status}
                    onChange={(e) => setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, status: e.target.value })}
                    style={{ width: '100%', padding: '8px 6px', borderRadius: '7px', border: '1px solid #CBD5E1', fontSize: '0.82rem' }}
                  >
                    <option value="Present">Present</option>
                    <option value="Holiday">Holiday</option>
                    <option value="Sunday">Sunday (Off)</option>
                    <option value="Leave">Casual Leave</option>
                    <option value="Absent">Absent (LOP)</option>
                    <option value="Half Day">Half Day</option>
                  </select>
                </div>
              </div>

              <div>
                <label style={{ display: 'block', fontSize: '0.75rem', fontWeight: 700, color: '#475569', marginBottom: '4px' }}>Remarks / Biometric Event Note</label>
                <input
                  type="text"
                  placeholder="Alphanumeric only (no special characters)"
                  value={attendanceAdjustmentModal.remarks || ''}
                  onChange={(e) => {
                    const val = sanitizeAlnumNoSpecial(e.target.value);
                    setAttendanceAdjustmentModal({ ...attendanceAdjustmentModal, remarks: val });
                    setAttendanceRemarksError('');
                  }}
                  style={{ width: '100%', padding: '8px 12px', borderRadius: '7px', border: attendanceRemarksError ? '1px solid #EF4444' : '1px solid #CBD5E1', fontSize: '0.82rem' }}
                />
                {attendanceRemarksError && <div style={{ color: '#DC2626', fontSize: '0.72rem', marginTop: '4px', fontWeight: 600 }}>{attendanceRemarksError}</div>}
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '10px' }}>
                <button
                  type="button"
                  onClick={() => setAttendanceAdjustmentModal(null)}
                  style={{ padding: '8px 16px', borderRadius: '7px', background: '#F1F5F9', border: '1px solid #CBD5E1', color: '#475569', fontWeight: 700, fontSize: '0.82rem', cursor: 'pointer' }}
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="btn-indigo-solid"
                  style={{ padding: '8px 18px', fontSize: '0.82rem', fontWeight: 700, cursor: 'pointer' }}
                >
                  Save Adjustment
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
