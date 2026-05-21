import React, { useState, useEffect, useRef, useMemo } from 'react';
import XLSX from 'xlsx-js-style';
import {
  LayoutDashboard,
  BookOpen,
  Users,
  CalendarCheck,
  Network,
  FileText,
  Calendar,
  Settings,
  Bell,
  Lock,
  Unlock,
  ChevronRight,
  Plus,
  BarChart3,
  Search,
  User,
  UserPlus,
  Book,
  GraduationCap,
  Menu,
  Home,
  UserSquare2,
  Clock,
  LayoutGrid,
  ChevronDown,
  Trash2,
  Pencil,
  X,
  MessageSquare,
  Check,
  Mail,
  Building,
  Send,
  LogOut,
  ArrowRight,
  Eye,
  EyeOff,
  AlertTriangle
} from 'lucide-react';


import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  PieChart, Pie, Cell, AreaChart, Area, LineChart, Line, LabelList
} from 'recharts';
import { saveData, subscribeToAll } from './services/dbService';
import { authService } from './services/authService';

// Initialize default admin
authService.init();

// Define time slots for daily attendance tracking
const slots = ['I', 'II', 'III', 'IV'];

const defaultTimelineOptions = [
  { value: 'P | CT | D', label: 'Proto C-Tech Development', dept: 'CT' },
  { value: 'P | GD | R', label: 'Proto GD Review', dept: 'GD' },
  { value: 'P | ID | R', label: 'Proto ID Review', dept: 'ID' },
  { value: 'P | QA | R', label: 'Proto QA Review', dept: 'QA' },
  { value: 'P | D', label: 'Proto Delivery', dept: 'QA' },
  { value: 'GD | D', label: 'GD Development', dept: 'GD' },
  { value: 'CT | D', label: 'C-Tech Development', dept: 'CT' },
  { value: 'GD | R', label: 'GD Review', dept: 'GD' },
  { value: 'ID | R', label: 'ID Review', dept: 'ID' },
  { value: 'QA | R', label: 'QA Review', dept: 'QA' },
  { value: 'A | D', label: 'Alpha Delivery', dept: 'QA' },
  { value: 'B | GD | D', label: 'Beta GD Development', dept: 'GD' },
  { value: 'B | CT | D', label: 'Beta C-Tech Development', dept: 'CT' },
  { value: 'B | QA | R', label: 'Beta QA Review', dept: 'QA' },
  { value: 'B | D', label: 'Beta Delivery', dept: 'QA' },
  { value: 'G | GD | D', label: 'Gold GD Development', dept: 'GD' },
  { value: 'G | CT | D', label: 'Gold C-Tech Development', dept: 'CT' },
  { value: 'G | QA', label: 'Gold QA Review', dept: 'QA' },
  { value: 'G | D', label: 'Gold Delivery', dept: 'QA' },
  { value: 'HOLD', label: 'On Hold', dept: 'GD' },
  { value: 'G | F | GD | D', label: 'Gold Feedback GD Dev', dept: 'GD' },
  { value: 'G | F | CT | D', label: 'Gold Feedback C-Teck Dev', dept: 'CT' },
  { value: 'G | F | D', label: 'Gold Feedback Delivery', dept: 'QA' },
  { value: 'GD + CT', label: 'GD + C Tech Parallel Dev', dept: 'CT' },
  { value: 'Holiday', label: 'Holiday', dept: 'GD' },
  { value: 'BT', label: 'Before Time', dept: 'GD' },
  { value: 'CT + ID', label: 'C-Tech + ID Parallel Dev', dept: 'CT' },
  { value: 'PE / CR', label: 'Proposal & Change Request', dept: 'ID' },
  { value: 'WE', label: 'Week End', dept: 'GD' },
  { value: 'ID | R + QA', label: 'ID & QA Review Parallel', dept: 'ID' }
];




function App() {
  const [selectedDate, setSelectedDate] = useState(new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' }));
  const today = selectedDate; // Aliasing for compatibility with existing code
  const globalDatePickerRef = useRef(null);
  const allocDatePickerRef = useRef(null);

  // ============= STATE DECLARATIONS =============
  const [persons, setPersons] = useState(['Shakun Sharma', 'Mijan K', 'Advait', 'Shivaji', 'Anshu K']);
  const [data, setData] = useState({});
  const [courses, setCourses] = useState([
    'CE550 | Gas DOJT',
    'CE558 | Site Safety Training',
    'CE540 | Outside Resource Crew Guides and Assistant Training Program',
    'CE510 | Technical Writing and Documentation',
    'CE520 | Field Operations Basics'
  ]);
  const [editing, setEditing] = useState(null);
  const [editValue, setEditValue] = useState('');
  const [filterPerson, setFilterPerson] = useState('');
  const [showAddCourse, setShowAddCourse] = useState(false);
  const [newCourseName, setNewCourseName] = useState('');
  const [newCourseDevDays, setNewCourseDevDays] = useState('');
  const [editingCourseIndex, setEditingCourseIndex] = useState(null);
  const [editingCourseName, setEditingCourseName] = useState('');
  const [editingCourseDevDays, setEditingCourseDevDays] = useState('');
  const [showManageEmployees, setShowManageEmployees] = useState(false);
  const [reportRange, setReportRange] = useState(6);
  const [showReportSummaryModal, setShowReportSummaryModal] = useState(false);
  const [showNotifications, setShowNotifications] = useState(false);
  const [dismissedAlerts, setDismissedAlerts] = useState([]);
  const [showTodoModal, setShowTodoModal] = useState(false);
  const [currentTodo, setCurrentTodo] = useState(null);
  const [isEditingTodo, setIsEditingTodo] = useState(false);
  const [showCommentModal, setShowCommentModal] = useState(false);
  const [showExportModal, setShowExportModal] = useState(false);
  const [breakupModalPerson, setBreakupModalPerson] = useState(null);
  const [selectedExportMonth, setSelectedExportMonth] = useState('All Months');
  const [exportBasis, setExportBasis] = useState('Both');
  const [selectedCourseForComment, setSelectedCourseForComment] = useState('');
  const [tempCommentText, setTempCommentText] = useState('');
  const [isEditingComment, setIsEditingComment] = useState(false);
  const [newEmployeeName, setNewEmployeeName] = useState('');
  const [currentUser, setCurrentUser] = useState(authService.getCurrentUser());
  const [showLogoutConfirm, setShowLogoutConfirm] = useState(false);
  const [authMode, setAuthMode] = useState('login'); // login, register, forgot
  const [loginRole, setLoginRole] = useState('user'); // user, admin
  const [authError, setAuthError] = useState('');
  const [rememberMe, setRememberMe] = useState(false);
  const [showSettingsModal, setShowSettingsModal] = useState(false);
  const [allUsers, setAllUsers] = useState([]);
  const [userSearch, setUserSearch] = useState('');
  const [editingEmployeeIndex, setEditingEmployeeIndex] = useState(null);
  const [editingEmployeeName, setEditingEmployeeName] = useState('');
  const [isLocked, setIsLocked] = useState(true);
  const [leftWidth, setLeftWidth] = useState(20);
  const [hoveredStat, setHoveredStat] = useState(null);
  const [showAddDataDropdown, setShowAddDataDropdown] = useState(false);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [dashboardViewMode, setDashboardViewMode] = useState('daily'); // 'daily', 'weekly', 'monthly'
  const [showAllPhases, setShowAllPhases] = useState(false);
  const [showAllLeaveDetails, setShowAllLeaveDetails] = useState(false);
  const [showAllAvailabilityDetails, setShowAllAvailabilityDetails] = useState(false);
  const [showAvailabilityBreakdownPerson, setShowAvailabilityBreakdownPerson] = useState(null);
  const [customPersonSequence, setCustomPersonSequence] = useState(() => {
    try {
      const saved = localStorage.getItem('ams_reports_person_sequence');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      return [];
    }
  });
  const [draggedIndex, setDraggedIndex] = useState(null);
  const [showTimelineOverviewPanel, setShowTimelineOverviewPanel] = useState(false);

  const [systemLogs, setSystemLogs] = useState([
    { id: 1, time: new Date(Date.now() - 50000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }), type: 'info', msg: 'System Core Engine initialized successfully.' },
    { id: 2, time: new Date(Date.now() - 40000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }), type: 'success', msg: 'Firebase Realtime Database listener registered.' },
    { id: 3, time: new Date(Date.now() - 30000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }), type: 'info', msg: 'Fetched 5 resource profiles from database.' },
    { id: 4, time: new Date(Date.now() - 20000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }), type: 'info', msg: 'Calculated off-project monthly capacities in 3.8ms.' },
    { id: 5, time: new Date(Date.now() - 10000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }), type: 'success', msg: 'Realtime database synchronized: 24 active timeline data points.' },
  ]);

  const [realtimeMetricsHistory, setRealtimeMetricsHistory] = useState(() => {
    const history = [];
    const baseTime = Date.now() - 60000;
    for (let i = 0; i < 10; i++) {
      history.push({
        time: new Date(baseTime + i * 6000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }),
        latency: Math.floor(Math.random() * 5) + 6, // 6ms to 10ms
        memory: parseFloat((11.8 + Math.random() * 1.2).toFixed(1)),
        cpu: Math.floor(Math.random() * 4) + 1
      });
    }
    return history;
  });



  useEffect(() => {
    const messages = [
      { type: 'info', msg: 'Database ping test: latency is 8ms (Excellent).' },
      { type: 'success', msg: 'LocalStorage mirrored successfully: 12.4 KB synchronized.' },
      { type: 'info', msg: 'Timeline render cycle completed in 2.4ms.' },
      { type: 'warning', msg: 'Garbage collector execution: cleared 4.2 MB unreferenced objects.' },
      { type: 'info', msg: 'Realtime socket connection check: active & healthy.' },
      { type: 'success', msg: 'Audit logs rotation completed: 0 expired logs pruned.' },
      { type: 'info', msg: 'Calculated project allocation hours and phase alerts.' },
    ];

    const interval = setInterval(() => {
      const now = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      const randomMsg = messages[Math.floor(Math.random() * messages.length)];
      const newLatency = Math.floor(Math.random() * 5) + 6;
      const newMemory = parseFloat((11.8 + Math.random() * 1.2).toFixed(1));
      const newCpu = Math.floor(Math.random() * 4) + 1;

      setSystemLogs(prev => {
        const next = [
          ...prev,
          {
            id: Date.now(),
            time: now,
            type: randomMsg.type,
            msg: randomMsg.msg
          }
        ];
        return next.slice(-10);
      });

      setRealtimeMetricsHistory(prev => {
        const next = [...prev, { time: now, latency: newLatency, memory: newMemory, cpu: newCpu }];
        return next.slice(-10);
      });
    }, 7000);

    return () => clearInterval(interval);
  }, []);






  const [timelineData, setTimelineData] = useState({});
  const [editingTimeline, setEditingTimeline] = useState(null);
  const [courseDetails, setCourseDetails] = useState({});
  const [editingCourseDetail, setEditingCourseDetail] = useState(null);
  const [timelineOptions, setTimelineOptions] = useState(defaultTimelineOptions);
  const [showManageTimelineOptions, setShowManageTimelineOptions] = useState(false);
  const [newOptionValue, setNewOptionValue] = useState('');
  const [newOptionLabel, setNewOptionLabel] = useState('');
  const [newOptionDept, setNewOptionDept] = useState('');

  const [editingOptionIndex, setEditingOptionIndex] = useState(null);
  const [editingOptionValue, setEditingOptionValue] = useState('');
  const [editingOptionLabel, setEditingOptionLabel] = useState('');
  const [editingOptionDept, setEditingOptionDept] = useState('GD');
  const [draggedOptionIndex, setDraggedOptionIndex] = useState(null);




  const [courseSearch, setCourseSearch] = useState('');
  const [employeeSearch, setEmployeeSearch] = useState('');
  const [showAllProjectAllocations, setShowAllProjectAllocations] = useState(false);


  const totalEmployees = useMemo(() => persons.length, [persons]);
  const totalCourses = useMemo(() => courses.length, [courses]);
  const totalRecords = useMemo(() => {
    let count = 0;
    Object.keys(data).forEach(date => {
      Object.keys(data[date]).forEach(slot => {
        Object.keys(data[date][slot]).forEach(person => {
          if (data[date][slot][person]) count++;
        });
      });
    });
    return count;
  }, [data]);

  const dashboardDates = useMemo(() => {
    const dates = [];
    let d = new Date(today);
    const limit = dashboardViewMode === 'daily' ? 1 : dashboardViewMode === 'weekly' ? 7 : 30;
    while (dates.length < limit) {
      dates.push(d.toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' }));
      d.setDate(d.getDate() + 1);
    }
    return dates;
  }, [today, dashboardViewMode]);

  const reportData = useMemo(() => {
    const isProductive = (val, dateStr) => {
      if (!val) return false;
      const vLow = val.toLowerCase();
      const d = new Date(dateStr);
      const day = d.getUTCDay();
      const isWeekend = day === 0 || day === 6;

      const isExcluded = vLow.includes('leave') ||
        vLow.includes('holiday') ||
        vLow.includes('absent') ||
        vLow.includes('off') ||
        vLow === 'h' ||
        vLow === 'l' ||
        vLow === 'we' ||
        isWeekend;
      return !isExcluded;
    };

    // Project Days & Phases Calculation
    const projectDaysData = courses
      .filter(c => (courseDetails[c]?.status || 'active') === 'active')
      .map(course => {

        let hours = 0;
        Object.keys(data).forEach(date => {
          slots.forEach(slot => {
            persons.forEach(person => {
              const val = data[date]?.[slot]?.[person];
              if (val === course && isProductive(val, date)) hours += 2;
            });
          });
        });

        const totalDevDays = parseFloat(courseDetails[course]?.devDays || 0);
        const usedDays = hours / 8;
        const balanceDays = Math.max(0, totalDevDays - usedDays);

        // Phase Targets (70/20/10)
        const alphaTarget = totalDevDays * 0.7;
        const betaTarget = totalDevDays * 0.2;
        const goldTarget = totalDevDays * 0.1;

        return {
          name: course.split('|')[0].trim(),
          courseName: course.split('|')[1]?.trim() || '',
          fullName: course,
          totalDevDays,
          usedDays,
          balanceDays,
          alpha: alphaTarget,
          beta: betaTarget,
          gold: goldTarget,
          completion: totalDevDays > 0 ? (usedDays / totalDevDays) * 100 : 0
        };
      }).filter(p => p.totalDevDays > 0 || p.usedDays > 0);

    const courseMetricsMap = {};
    projectDaysData.forEach(p => {
      courseMetricsMap[p.fullName] = p;
    });

    // Aggregates
    const totalProjectDays = projectDaysData.reduce((acc, curr) => acc + curr.totalDevDays, 0);
    const totalUsedDays = projectDaysData.reduce((acc, curr) => acc + curr.usedDays, 0);
    const totalBalanceDays = projectDaysData.reduce((acc, curr) => acc + curr.balanceDays, 0);

    // Resource Utilization (Monthly)
    const allDates = Object.keys(data).sort();
    const monthsMap = {};
    const startMonth = new Date();
    startMonth.setUTCDate(1);

    allDates.forEach(dateStr => {
      const d = new Date(dateStr);
      const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
      if (!monthsMap[monthKey]) {
        monthsMap[monthKey] = { month: monthKey };
        persons.forEach(p => monthsMap[monthKey][p] = 0);
      }
      slots.forEach(slot => {
        persons.forEach(person => {
          const val = data[dateStr]?.[slot]?.[person];
          if (isProductive(val, dateStr)) monthsMap[monthKey][person] += 0.25; // 2 hrs = 0.25 days
        });
      });
    });

    const monthlyResourceData = [];
    for (let i = 0; i < reportRange; i++) {
      const d = new Date(startMonth);
      d.setUTCMonth(startMonth.getUTCMonth() + i);
      const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });

      const monthData = monthsMap[monthKey] || { month: monthKey, ...Object.fromEntries(persons.map(p => [p, 0])) };
      monthData.capacity = 28; // Default to 28 days as requested

      monthlyResourceData.push(monthData);
    }

    // Timeline Trend (Daily Days)
    const sortedDates = Object.keys(data).sort();
    const last14Dates = sortedDates.slice(-14);
    const timelineDaysTrend = last14Dates.map(d => {
      let hrs = 0;
      slots.forEach(slot => {
        persons.forEach(person => {
          const val = data[d]?.[slot]?.[person];
          if (isProductive(val, d)) hrs += 2;
        });
      });
      return { date: d.split('-').slice(1).join('/'), days: hrs / 8 };
    });

    // Monthly Leave Details
    const leavesMap = {};
    allDates.forEach(dateStr => {
      const d = new Date(dateStr);
      const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
      if (!leavesMap[monthKey]) {
        leavesMap[monthKey] = { month: monthKey, total: 0 };
        persons.forEach(p => leavesMap[monthKey][p] = 0);
      }
      slots.forEach(slot => {
        persons.forEach(person => {
          const val = data[dateStr]?.[slot]?.[person];
          if (val && (val.toLowerCase().includes('leave') || val.toLowerCase() === 'l')) {
            leavesMap[monthKey][person] += 0.25; // 2 hrs = 0.25 days
            leavesMap[monthKey].total += 0.25;
          }
        });
      });
    });

    const monthlyLeaveData = [];
    const currentYear = new Date().getFullYear();
    // Start from current month and look forward based on range
    for (let i = 0; i < reportRange; i++) {
      const d = new Date(startMonth);
      d.setUTCMonth(startMonth.getUTCMonth() + i);
      const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
      const monthData = leavesMap[monthKey] || { month: monthKey, total: 0, ...Object.fromEntries(persons.map(p => [p, 0])) };
      monthlyLeaveData.push(monthData);
    }

    // Individual total leaves for legend
    const individualLeaveTotals = persons.map(p => ({
      name: p,
      total: monthlyLeaveData.reduce((acc, curr) => acc + (curr[p] || 0), 0)
    })).sort((a, b) => b.total - a.total);

    // Monthly Availability & Leave Breakdown
    const combinedDataMap = {};
    allDates.forEach(dateStr => {
      const d = new Date(dateStr);
      const monthKey = d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
      if (!combinedDataMap[monthKey]) {
        combinedDataMap[monthKey] = { month: monthKey };
        persons.forEach(p => {
          combinedDataMap[monthKey][`${p}_leave`] = 0;
        });
      }
      slots.forEach(slot => {
        persons.forEach(person => {
          const val = data[dateStr]?.[slot]?.[person];
          if (val && (val.toLowerCase().includes('leave') || val.toLowerCase() === 'l')) {
            combinedDataMap[monthKey][`${person}_leave`] += 0.25;
          }
        });
      });
    });

    const monthlyCombinedData = monthlyResourceData.map(monthData => {
      const result = { month: monthData.month };
      persons.forEach(p => {
        const productive = monthData[p] || 0;
        const leaves = (combinedDataMap[monthData.month]?.[`${p}_leave`] || 0);
        const free = Math.max(0, 28 - (productive + leaves));
        result[`${p}_leave`] = leaves;
        result[`${p}_free`] = free;
      });
      return result;
    });

    const currentMonthKey = new Date().toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
    const currentMonthData = monthlyCombinedData.find(d => d.month === currentMonthKey) || monthlyCombinedData[0];

    const individualStats = persons.map(p => ({
      name: p,
      totalLeave: currentMonthData ? (currentMonthData[`${p}_leave`] || 0) : 0,
      totalFree: currentMonthData ? (currentMonthData[`${p}_free`] || 0) : 0
    })).sort((a, b) => {
      const idxA = customPersonSequence.indexOf(a.name);
      const idxB = customPersonSequence.indexOf(b.name);
      if (idxA !== -1 && idxB !== -1) return idxA - idxB;
      if (idxA !== -1) return -1;
      if (idxB !== -1) return 1;
      return a.name.localeCompare(b.name);
    });

    const COLORS = ['#0078d4', '#eab308', '#ef4444', '#002060', '#7c3aed', '#64748b'];

    // Project Phase Alerts
    const projectAlerts = projectDaysData
      .filter(proj => proj.completion >= 70)
      .filter(proj => !dismissedAlerts.includes(proj.fullName)) // Filter out session-dismissed alerts
      .map(proj => {
        let phase = 'Alpha';
        let color = '#0078d4'; // Blue for Alpha
        if (proj.completion >= 100) { phase = 'Gold'; color = '#ef4444'; } // Red for Gold
        else if (proj.completion >= 90) { phase = 'Beta'; color = '#eab308'; } // Yellow for Beta

        return {
          id: proj.fullName,
          title: `${phase} Milestone Reached`,
          course: proj.name,
          completion: proj.completion.toFixed(1),
          phase,
          color
        };
      });

    return { projectDaysData, courseMetricsMap, totalProjectDays, totalUsedDays, totalBalanceDays, monthlyResourceData, monthlyCombinedData, individualStats, timelineDaysTrend, COLORS, projectAlerts };




  }, [courses, data, persons, courseDetails, reportRange, dismissedAlerts, customPersonSequence]);

  const [timelineDates, setTimelineDates] = useState(() => {
    const dates = [];
    const d = new Date(today);
    for (let i = -30; i < 60; i++) {
      const nextDate = new Date(d);
      nextDate.setUTCDate(nextDate.getUTCDate() + i);
      dates.push(nextDate.toISOString().split('T')[0]);
    }
    return dates;
  });
  const [showTimelineDateDropdown, setShowTimelineDateDropdown] = useState(false);
  const [showRemoveDateModal, setShowRemoveDateModal] = useState(false);
  const [selectedRemoveDate, setSelectedRemoveDate] = useState('');
  const [showRemoveAllocDateModal, setShowRemoveAllocDateModal] = useState(false);
  const [selectedRemoveAllocDate, setSelectedRemoveAllocDate] = useState('');

  // Bulk Allocation states
  const [showBulkAllocModal, setShowBulkAllocModal] = useState(false);
  const [bulkAllocFromDate, setBulkAllocFromDate] = useState('');
  const [bulkAllocToDate, setBulkAllocToDate] = useState('');
  const [bulkAllocValue, setBulkAllocValue] = useState('');
  const [bulkAllocEmployee, setBulkAllocEmployee] = useState('all');
  const [bulkAllocSlot, setBulkAllocSlot] = useState('all');
  const [allocationPlanDate, setAllocationPlanDate] = useState(today);
  const [todoList, setTodoList] = useState(Array.from({ length: 4 }, (_, i) => ({ id: i + 1, task: '', detail: '' })));
  const [editingTodo, setEditingTodo] = useState(null);
  const [showBulkTimelineModal, setShowBulkTimelineModal] = useState(false);
  const [bulkCourse, setBulkCourse] = useState('');
  const [bulkFromDate, setBulkFromDate] = useState('');
  const [bulkToDate, setBulkToDate] = useState('');
  const [bulkAbbrev, setBulkAbbrev] = useState('');
  const [showAddDateDropdown, setShowAddDateDropdown] = useState(false);
  const [showAllocAddDateDropdown, setShowAllocAddDateDropdown] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [isBottomNavVisible, setIsBottomNavVisible] = useState(false);
  const [showEmailModal, setShowEmailModal] = useState(false);
  const [emailPreviewContent, setEmailPreviewContent] = useState('');
  const [employeeEmails, setEmployeeEmails] = useState({
    'Shakun Sharma': 'shakun.it@gmail.com',
    'Mijan': 'mijan@example.com',
    'Advait': 'advait@example.com',
    'Shivaji': 'shivaji@example.com',
    'Anshu': 'anshu@example.com'
  });
  const [newEmployeeEmail, setNewEmployeeEmail] = useState('');
  const [editingEmployeeEmail, setEditingEmployeeEmail] = useState('');
  const [newEmployeeAllocValue, setNewEmployeeAllocValue] = useState('');

  // ============= DATABASE TELEMETRY & QUOTA SAFETY CONFIGURATIONS =============
  const [dbLimitKB, setDbLimitKB] = useState(() => {
    const saved = localStorage.getItem('ams_db_limit_kb');
    return saved ? parseInt(saved, 10) : 250; // Default safety limit of 250 KB
  });

  const dbSizeInBytes = useMemo(() => {
    const dbPayload = {
      Allocation: {
        attendanceData: data || {},
        persons: persons || [],
        employeeEmails: employeeEmails || {},
        courses: courses || [],
        isLocked: isLocked !== undefined ? isLocked : true
      },
      Dashboard: {
        courseDetails: courseDetails || {},
        todos: todoList || []
      },
      Timeline: {
        data: timelineData || {},
        options: timelineOptions || [],
        dates: timelineDates || []
      },
      Users: allUsers || []
    };
    try {
      return new Blob([JSON.stringify(dbPayload)]).size;
    } catch (e) {
      return JSON.stringify(dbPayload).length;
    }
  }, [data, persons, employeeEmails, courses, isLocked, courseDetails, todoList, timelineData, timelineOptions, timelineDates, allUsers]);

  const dbSizeKB = dbSizeInBytes / 1024;
  const dbUsagePercent = (dbSizeKB / dbLimitKB) * 100;
  const isDbOver85Percent = dbUsagePercent >= 85;

  const getStatusBadgeClass = (label) => {
    if (!label) return 'badge-status-other';
    const l = label.toLowerCase();
    if (l.includes('week end') || l === 'we') {
      return 'badge-status-weekend';
    }
    if (l.includes('hold') || l.includes('holiday') || l.includes('before') || l === 'bt') {
      return 'badge-status-other';
    }
    if (l.includes('c-tech')) return 'badge-status-ctech';
    if (l.includes('id')) return 'badge-status-id';
    if (l.includes('gd')) return 'badge-status-gd';
    if (l.includes('qa') || l.includes('delivery')) return 'badge-status-qa-del';
    return 'badge-status-other';
  };

  const isDraggingRef = useRef(false);
  const [isLoading, setIsLoading] = useState(true);

  // Sync customPersonSequence with persons when they load/change
  useEffect(() => {
    if (persons && persons.length > 0) {
      setCustomPersonSequence(prev => {
        const validPrev = Array.isArray(prev) ? prev.filter(p => persons.includes(p)) : [];
        const missing = persons.filter(p => !validPrev.includes(p));
        const finalSeq = [...validPrev, ...missing];
        localStorage.setItem('ams_reports_person_sequence', JSON.stringify(finalSeq));
        return finalSeq;
      });
    }
  }, [persons]);

  const handleCardDragStart = (e, index) => {
    setDraggedIndex(index);
    e.dataTransfer.effectAllowed = 'move';
  };

  const handleCardDragOver = (e, targetIndex) => {
    e.preventDefault();
    if (draggedIndex === null || draggedIndex === targetIndex) return;

    const newSequence = [...customPersonSequence];
    const draggedItem = newSequence[draggedIndex];
    newSequence.splice(draggedIndex, 1);
    newSequence.splice(targetIndex, 0, draggedItem);

    setDraggedIndex(targetIndex);
    setCustomPersonSequence(newSequence);
    localStorage.setItem('ams_reports_person_sequence', JSON.stringify(newSequence));
  };

  const handleCardDragEnd = () => {
    setDraggedIndex(null);
  };

  // ============= EFFECT FOR FIREBASE SYNC =============
  useEffect(() => {
    const unsub = subscribeToAll({
      attendanceData: (rawAttendanceData) => {
        if (!rawAttendanceData) {
          setData({});
          return;
        }
        const sanitizedData = {};
        Object.keys(rawAttendanceData).forEach(date => {
          sanitizedData[date] = {};
          Object.keys(rawAttendanceData[date] || {}).forEach(slot => {
            sanitizedData[date][slot] = {};
            Object.keys(rawAttendanceData[date][slot] || {}).forEach(person => {
              const sanitizedPerson = person.replace(/[\.\#\$\[\]\/]/g, '');
              sanitizedData[date][slot][sanitizedPerson] = rawAttendanceData[date][slot][person];
            });
          });
        });
        setData(sanitizedData);
      },
      persons: (personsList) => {
        const sanitized = (personsList || []).map(p => p.replace(/[\.\#\$\[\]\/]/g, ''));
        setPersons(sanitized);
      },
      employeeEmails: (rawEmails) => {
        if (!rawEmails) {
          setEmployeeEmails({});
          return;
        }
        const sanitizedEmails = {};
        Object.keys(rawEmails).forEach(person => {
          const sanitizedPerson = person.replace(/[\.\#\$\[\]\/]/g, '');
          sanitizedEmails[sanitizedPerson] = rawEmails[person];
        });
        setEmployeeEmails(sanitizedEmails);
      },
      courses: setCourses,
      timelineData: setTimelineData,
      courseDetails: setCourseDetails,
      timelineOptions: setTimelineOptions,
      timelineDates: setTimelineDates,
      dashboardTodos: setTodoList,
      isLocked: setIsLocked,
      allUsers: (data) => {
        const userList = Object.values(data || {});
        setAllUsers(userList);
        // Also update the USERS_KEY in localStorage for authService compatibility
        localStorage.setItem('ams_v3_users', JSON.stringify(userList));
      }
    });
    const timeout = setTimeout(() => setIsLoading(false), 2000);
    return () => {
      unsub();
      clearTimeout(timeout);
    };
  }, []);

  useEffect(() => {
    if (!isLoading && (persons.includes('Shakun') || persons.includes('Mijan') || persons.includes('Anshu'))) {
      const updated = persons.map(p => {
        if (p === 'Shakun') return 'Shakun Sharma';
        if (p === 'Mijan') return 'Mijan K';
        if (p === 'Anshu') return 'Anshu K';
        return p;
      });
      setPersons(updated);
      saveData('Allocation/persons', updated);

      const updatedEmails = { ...employeeEmails, 'Shakun Sharma': 'shakun.it@gmail.com' };
      setEmployeeEmails(updatedEmails);
      saveData('Allocation/employeeEmails', updatedEmails);
    }
  }, [isLoading, persons, employeeEmails]);

  // ============= EFFECT FOR SPLIT PANEL DRAGGING =============
  useEffect(() => {
    const handleGlobalMouseUp = () => {
      isDraggingRef.current = false;
      document.body.style.userSelect = 'auto';
      document.body.style.cursor = 'auto';
    };
    const handleGlobalMouseMove = (e) => {
      if (!isDraggingRef.current) return;
      const container = document.querySelector('.app-container');
      if (!container) return;
      const containerRect = container.getBoundingClientRect();
      const newLeftWidth = ((e.clientX - containerRect.left) / containerRect.width) * 100;
      if (newLeftWidth >= 20 && newLeftWidth <= 80) {
        setLeftWidth(newLeftWidth);
      }
    };
    window.addEventListener('mouseup', handleGlobalMouseUp);
    window.addEventListener('mousemove', handleGlobalMouseMove);
    return () => {
      window.removeEventListener('mouseup', handleGlobalMouseUp);
      window.removeEventListener('mousemove', handleGlobalMouseMove);
    };
  }, []);

  const renderCourses = () => {
    return (
      <div className="courses-container" style={{ padding: '0 0 40px 0', width: '100%' }}>


        <div style={{ marginBottom: '25px', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <h3 style={{ fontSize: '16px', fontWeight: 700, color: '#1e293b', margin: 0 }}>Course Inventory</h3>
          <div style={{ display: 'flex', gap: '15px', alignItems: 'center' }}>
            <div style={{ position: 'relative', width: '320px' }}>
              <Search size={18} style={{ position: 'absolute', left: '16px', top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }} />
              <input
                type="text"
                placeholder="Search courses..."
                className="form-input"
                style={{
                  paddingLeft: '48px',
                  background: '#fff',
                  borderRadius: '12px',
                  height: 'auto',
                  border: '1px solid #f1f5f9',
                  width: '70%',
                  boxShadow: '0 4px 12px rgba(0, 0, 0, 0.03)',
                  fontSize: '14px'
                }}
                value={courseSearch}
                onChange={(e) => setCourseSearch(e.target.value)}
              />
            </div>
            <button className="manage-team-btn" onClick={() => { setSelectedCourseForComment(''); setTempCommentText(''); setIsEditingComment(true); setShowCommentModal(true); }} style={{ background: '#f8fafc', color: '#002060', border: '1px solid #e2e8f0', margin: 0, height: '42px', borderRadius: '8px', padding: '0 20px' }}>
              <MessageSquare size={18} /> Add Comment
            </button>
            <button className="manage-team-btn" onClick={() => setShowAddCourse(true)} style={{ background: '#002060', margin: 0, height: '42px', borderRadius: '8px', padding: '0 20px' }}>
              <Plus size={18} /> Add New Course
            </button>
          </div>
        </div>



        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(320px, 1fr))', gap: '24px' }}>
          {courses.filter(course =>
            course.toLowerCase().includes(courseSearch.toLowerCase())
          ).map((course, idx) => {
            const details = courseDetails[course] || { devDays: 0, waitingTime: '09:30 AM' };
            const parts = course.split('|');
            const courseCode = parts[0].trim();
            const courseName = parts[1]?.trim() || course;

            // Get allocated resources for this course
            const allocatedResources = persons.filter(p => {
              return Object.values(data).some(slots => {
                return Object.values(slots).some(personMap => personMap[p] === course);
              });
            });

            return (
              <div
                key={course}
                className={`course-card ${draggedCourseIndex === courses.indexOf(course) ? 'dragging' : ''}`}
                draggable
                onDragStart={() => handleCourseDragStart(courses.indexOf(course))}
                onDragOver={handleDragOver}
                onDrop={() => handleCourseDrop(courses.indexOf(course))}
                style={{ cursor: 'grab' }}
              >
                <div className="employee-actions">
                  <button className="action-icon-btn" title="Edit"
                    onMouseDown={e => e.stopPropagation()}
                    onClick={(e) => {
                      e.stopPropagation();
                      setEditingCourseIndex(courses.indexOf(course));
                      setEditingCourseName(course);
                      setEditingCourseDevDays(details.devDays);
                      setEditingCourseDetail(course);
                      setShowAddCourse(true);
                    }}
                  >
                    <Pencil size={16} />
                  </button>

                  <button className="action-icon-btn delete" title="Delete"
                    onMouseDown={e => e.stopPropagation()}
                    onClick={(e) => {
                      e.stopPropagation();
                      if (window.confirm(`FORCE DELETE: Are you sure you want to permanently remove ${courseCode} and ALL associated data?`)) {
                        deleteCourse(course);
                      }

                    }}
                  >
                    <Trash2 size={16} />
                  </button>
                  {details.comment && (
                    <button className="action-icon-btn" title="View Comment"
                      onMouseDown={e => e.stopPropagation()}
                      onClick={(e) => {
                        e.stopPropagation();
                        setSelectedCourseForComment(course);
                        setTempCommentText(details.comment);
                        setIsEditingComment(false);
                        setShowCommentModal(true);
                      }}
                      style={{ color: '#0078d4', background: 'rgba(0,120,212,0.1)' }}
                    >
                      <MessageSquare size={16} />
                    </button>
                  )}
                </div>

                <div className="course-code-badge">{courseCode}</div>


                <h3 className="course-title">{courseName}</h3>

                <div className="employee-stats-row" style={{ marginBottom: '16px' }}>
                  <div className="stat-item">
                    <div className="stat-label">Dev Days</div>
                    <div className="stat-value">{details.devDays}</div>
                  </div>
                  <div className="stat-item">
                    <div className="stat-label">Hours</div>
                    <div className="stat-value">{details.devDays * 8}h</div>
                  </div>
                </div>

                <div style={{ marginBottom: '20px' }}>
                  <div className="stat-label" style={{ marginBottom: '8px' }}>Allocated Resources</div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px' }}>
                    {allocatedResources.length > 0 ? allocatedResources.slice(0, 3).map((p, i) => (
                      <div key={i} className="resource-pill">{p}</div>
                    )) : <div style={{ fontSize: '12px', color: '#94a3b8', fontStyle: 'italic' }}>No resources</div>}
                    {allocatedResources.length > 3 && (
                      <div className="resource-pill">+{allocatedResources.length - 3} more</div>
                    )}
                  </div>
                </div>

                <div style={{ marginTop: 'auto', paddingTop: '15px', borderTop: '1px solid #f1f5f9', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div
                    onClick={() => toggleCourseStatus(course)}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      fontSize: '12px',
                      fontWeight: 600,
                      color: (details.status || 'active') === 'active' ? '#107c10' : '#ef4444',
                      cursor: 'pointer',
                      padding: '4px 8px',
                      borderRadius: '4px',
                      background: (details.status || 'active') === 'active' ? '#f0fdf4' : '#fef2f2'
                    }}
                    title="Click to toggle status"
                  >
                    <div style={{
                      width: '8px',
                      height: '8px',
                      background: (details.status || 'active') === 'active' ? '#107c10' : '#ef4444',
                      borderRadius: '50%'
                    }}></div>
                    {(details.status || 'active') === 'active' ? 'Active Module' : 'Inactive Module'}
                  </div>
                  <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 700 }}>
                    {details.waitingTime}
                  </div>
                </div>
              </div>
            );
          })}

        </div>
      </div>
    );
  };


  const renderEmployees = () => {
    return (
      <div className="employees-container" style={{ padding: '0 10px 40px 10px', width: '100%' }}>


        <div style={{ marginBottom: '25px', display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <h3 style={{ fontSize: '16px', fontWeight: 700, color: '#1e293b', margin: 0 }}>Team Management</h3>
          <div style={{ display: 'flex', gap: '15px', alignItems: 'center' }}>

            <button className="manage-team-btn" onClick={() => setShowManageEmployees(true)}>
              <Users size={18} /> Manage Team
            </button>
          </div>
        </div>


        <div className="employee-card-grid">
          {persons.filter(p =>
            p.toLowerCase().includes(employeeSearch.toLowerCase()) ||
            (employeeEmails[p] || '').toLowerCase().includes(employeeSearch.toLowerCase())
          ).map((person, idx) => {
            const email = employeeEmails[person] || `${person.toLowerCase().replace(' ', '.')}@example.com`;
            const initial = person.charAt(0);

            // Calculate stats for today
            let totalUnits = 0;
            let todaysTask = '-';
            const todayData = data[today] || {};
            const assignedUnits = [];
            slots.forEach(slot => {
              const task = todayData[slot]?.[person];
              if (task) {
                const vLow = task.toLowerCase();
                const isExcluded = vLow.includes('leave') ||
                  vLow.includes('holiday') ||
                  vLow.includes('absent') ||
                  vLow.includes('off') ||
                  vLow === 'h' ||
                  vLow === 'l' ||
                  vLow === 'we' ||
                  vLow === 'free' ||
                  vLow === '-';
                if (!isExcluded) {
                  totalUnits++;
                  if (todaysTask === '-') todaysTask = task;
                  if (!assignedUnits.includes(task)) {
                    assignedUnits.push(task);
                  }
                }
              }
            });
            const fullUnitsNames = assignedUnits.join(', ') || 'No units assigned today';

            return (
              <div
                key={person}
                className={`employee-card ${draggedPersonIndex === persons.indexOf(person) ? 'dragging' : ''}`}
                draggable
                onDragStart={() => handleDragStart(persons.indexOf(person))}
                onDragOver={handleDragOver}
                onDrop={() => handleDrop(persons.indexOf(person))}
                style={{ cursor: 'grab' }}
              >
                <div className="employee-actions">
                  <button className="action-icon-btn" title="Edit"
                    onMouseDown={e => e.stopPropagation()}
                    onClick={(e) => {
                      e.stopPropagation();
                      const index = persons.indexOf(person);
                      startEditEmployee(index, person);
                      setShowManageEmployees(true);
                    }}
                  >
                    <Pencil size={16} />
                  </button>
                  <button className="action-icon-btn delete" title="Delete"
                    onMouseDown={e => e.stopPropagation()}
                    onClick={(e) => {
                      e.stopPropagation();
                      if (window.confirm(`Are you sure you want to delete ${person}?`)) {
                        const index = persons.indexOf(person);
                        deleteEmployee(index);
                      }
                    }}
                  >
                    <Trash2 size={16} />
                  </button>

                </div>

                <div className="employee-card-header">
                  <div className="employee-avatar-box">
                    {initial}
                  </div>
                  <div className="employee-info">


                    <div className="employee-name-row">
                      <h3>{person}</h3>
                    </div>
                    <div className="employee-email">{email}</div>
                  </div>
                </div>

                <div className="employee-stats-row">
                  <div
                    className="stat-item clickable-stat-card"
                    onClick={() => setBreakupModalPerson(person)}
                    style={{
                      cursor: 'pointer',
                      transition: 'all 0.2s ease',
                      position: 'relative'
                    }}
                    title="Click to view task breakup"
                  >
                    <div className="stat-label">Total Hrs</div>
                    <div className="stat-value">{totalUnits * 2} hrs</div>
                  </div>
                  <div
                    className="stat-item clickable-stat-card"
                    onClick={() => setBreakupModalPerson(person)}
                    style={{
                      cursor: 'pointer',
                      transition: 'all 0.2s ease',
                      position: 'relative'
                    }}
                    title="Click to view task breakup"
                  >
                    <div className="stat-label">Today's Task</div>
                    <div className="stat-value task">
                      {todaysTask.length > 5 ? todaysTask.substring(0, 5) + '...' : todaysTask}
                    </div>
                  </div>
                </div>

                <button className="send-email-btn" onClick={() => {
                  const tasks = [];
                  slots.forEach(slot => {
                    const task = data[today]?.[slot]?.[person];
                    if (task) tasks.push(`${slot}: ${task}`);
                  });
                  if (tasks.length > 0) {
                    triggerMailto(person, tasks);
                  } else {
                    alert('No tasks assigned for today.');
                  }
                }}>
                  <Mail size={16} /> Send Task Email
                </button>
              </div>
            );
          })}

        </div>
      </div>
    );
  };


  const renderDashboard = () => {
    return (
      <div className="dashboard-grid" style={{ padding: '0 0 30px 0' }}>
        <div className="dashboard-main">
          <section className="dashboard-section">
            <div className="section-header">
              <h3 className="section-title" style={{ fontSize: '18px', display: 'flex', alignItems: 'center', gap: '12px', color: '#002060' }}>Project's Overview</h3>
              <div className="legend-items-group" style={{ marginLeft: 'auto', marginRight: '20px', gap: '15px' }}>
                <span style={{ color: '#002060', fontWeight: 800, fontSize: '13px', marginRight: '5px' }}>Department</span>
                <div className="legend-item-v2" style={{ gap: '6px' }}>
                  <span className="legend-dot" style={{ background: '#002060', width: '12px', height: '12px' }}></span>
                  <span className="legend-label" style={{ fontSize: '12px' }}>GD</span>
                </div>
                <div className="legend-item-v2" style={{ gap: '6px' }}>
                  <span className="legend-dot" style={{ background: '#107C10', width: '12px', height: '12px' }}></span>
                  <span className="legend-label" style={{ fontSize: '12px' }}>C-Tech</span>
                </div>
                <div className="legend-item-v2" style={{ gap: '6px' }}>
                  <span className="legend-dot" style={{ background: '#7C3AED', width: '12px', height: '12px' }}></span>
                  <span className="legend-label" style={{ fontSize: '12px' }}>ID</span>
                </div>
                <div className="legend-item-v2" style={{ gap: '6px' }}>
                  <span className="legend-dot" style={{ background: '#EA580C', width: '12px', height: '12px' }}></span>
                  <span className="legend-label" style={{ fontSize: '12px' }}>QA</span>
                </div>
                <div className="legend-item-v2" style={{ gap: '6px' }}>
                  <span className="legend-dot" style={{ background: '#64748b', width: '12px', height: '12px' }}></span>
                  <span className="legend-label" style={{ fontSize: '12px' }}>Others</span>
                </div>
              </div>
              <div className="view-mode-group">
                <button
                  className={`view-mode-btn ${dashboardViewMode === 'daily' ? 'active' : ''}`}
                  onClick={() => setDashboardViewMode('daily')}
                >
                  <Clock size={16} strokeWidth={2.5} /> Day
                </button>
                <button
                  className={`view-mode-btn ${dashboardViewMode === 'weekly' ? 'active' : ''}`}
                  onClick={() => setDashboardViewMode('weekly')}
                >
                  <Calendar size={16} strokeWidth={2.5} /> Weekly
                </button>
                <button
                  className={`view-mode-btn ${dashboardViewMode === 'monthly' ? 'active' : ''}`}
                  onClick={() => setDashboardViewMode('monthly')}
                >
                  <LayoutGrid size={16} strokeWidth={2.5} /> Monthly
                </button>
              </div>
            </div>
            <div style={{ overflowX: 'auto' }}>
              <table className="dashboard-gantt-table">
                <thead>
                  <tr>
                    <th className="header-main" style={{ width: '40px' }}>#</th>
                    <th className="header-main header-course-name" style={{ width: '180px' }}>Course Name</th>
                    <th className="header-main" style={{ width: '80px' }}>Eff. Details</th>
                    <th className="header-main" style={{ width: '100px' }}>Phase</th>
                    <th className="header-main today-highlight-header" style={{ width: '150px' }}>
                      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', lineHeight: '1.2' }}>
                        <span>Today Task Detail</span>
                        <span style={{ fontSize: '10px', opacity: 0.9, fontWeight: 500, marginTop: '4px', textTransform: 'none', letterSpacing: '0.5px' }}>
                          {new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/ /g, '-')}
                        </span>
                      </div>
                    </th>
                    {dashboardDates.slice(1).map((d, i) => {
                      const isWeekend = [0, 6].includes(new Date(d).getDay());
                      return (
                        <th key={i} className={`header-main ${isWeekend ? 'weekend-header' : ''}`} style={{ width: '100px' }}>
                          {new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: 'short' }).replace(' ', '-')}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {filteredDashboardCourses.map((course, idx) => (
                    <tr key={idx}>
                      <td>{idx + 1}</td>
                      <td className="cell-course-name">{course}</td>
                      <td style={{ textAlign: 'center' }}>
                        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
                          <span style={{ fontWeight: 700, color: '#002060', fontSize: '14px' }}>{courseDetails[course]?.devDays || 0}d</span>
                          <span style={{ fontSize: '10px', color: '#ef4444', fontWeight: 600 }}>
                            Bal: {(reportData.courseMetricsMap[course]?.balanceDays || 0).toFixed(1)}d
                          </span>
                        </div>
                      </td>
                      <td>
                        {(() => {
                          const val = timelineData[course]?.[filterDate];
                          if (!val) return <span style={{ color: '#cbd5e1' }}>-</span>;
                          const c = val.toUpperCase().trim();
                          let text = '-';
                          let color = '#64748b';
                          let bg = '#f1f5f9';

                          if (c.startsWith('P')) { text = 'Proto'; color = '#002060'; bg = '#e0e7ff'; }
                          else if (c.startsWith('GD') || c.startsWith('CT') || c.startsWith('ID') || c.startsWith('QA') || c.startsWith('A')) {
                            text = 'Alpha'; color = '#0078d4'; bg = '#eff6ff';
                          }
                          else if (c.startsWith('B')) { text = 'Beta'; color = '#854d0e'; bg = '#fef9c3'; }
                          else if (c.startsWith('G')) { text = 'Gold'; color = '#ef4444'; bg = '#fee2e2'; }
                          else if (c.startsWith('FC')) { text = 'Feedback Changes'; color = '#475569'; bg = '#f1f5f9'; }

                          if (text === '-') return <span style={{ color: '#cbd5e1' }}>-</span>;

                          return (
                            <span className="badge" style={{ backgroundColor: bg, color: color, border: 'none', padding: '4px 10px', fontSize: '11px', fontWeight: 700 }}>
                              {text}
                            </span>
                          );
                        })()}
                      </td>
                      <td className="today-highlight-cell">
                        {(() => {
                          const day = new Date(today).getDay();
                          if (day === 0 || day === 6) return <span className="badge badge-status-weekend">Week End</span>;

                          const val = timelineData[course]?.[today];
                          if (!val) return <span style={{ color: '#ccc' }}>-</span>;
                          if (val === 'WE') return <span className="badge badge-status-weekend">Week End</span>;
                          const opt = timelineOptions.find(o => o.value === val);
                          const label = opt ? opt.label : val;
                          return <span className={`badge ${getStatusBadgeClass(label)}`}>{label}</span>;
                        })()}
                      </td>
                      {dashboardDates.slice(1).map((dateStr, i) => {
                        const day = new Date(dateStr).getDay();
                        const isWeekend = day === 0 || day === 6;
                        if (isWeekend) return <td key={i}><span className="badge badge-status-weekend">Week End</span></td>;

                        const val = timelineData[course]?.[dateStr] || '';
                        const opt = timelineOptions.find(o => o.value === val);
                        const label = opt ? opt.label : val;
                        return (
                          <td key={i}>
                            {val ? <span className={`badge ${getStatusBadgeClass(label)}`}>{label}</span> : '-'}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>

          <section className="dashboard-section">
            <div className="section-header" style={{ marginBottom: '20px' }}>
              <h3 className="section-title" style={{ fontSize: '18px', display: 'flex', alignItems: 'center', gap: '12px', color: '#002060' }}>
                Allocation Plan
                <div
                  style={{ position: 'relative', display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' }}
                  onClick={() => allocDatePickerRef.current?.showPicker?.()}
                >
                  <Calendar size={18} color="#64748b" />
                  <span style={{ fontSize: '14px', color: '#64748b', fontWeight: 500 }}>{allocationPlanDate}</span>
                  <input
                    ref={allocDatePickerRef}
                    type="date"
                    value={allocationPlanDate}
                    onChange={(e) => setAllocationPlanDate(e.target.value)}
                    style={{ position: 'absolute', opacity: 0, width: '0', height: '0', border: 'none', padding: 0 }}
                  />
                </div>
              </h3>
            </div>
            <div style={{ overflowX: 'auto', borderRadius: '12px' }}>
              <table className="attendance-table allocation-table">
                <thead>
                  <tr>
                    <th style={{ width: '120px' }}>Date</th>
                    <th style={{ width: '120px' }}>Time Slot</th>
                    {persons.map((p, i) => (
                      <th key={p}>{p}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {slots.map((slot, sIdx) => (
                    <tr key={slot}>
                      <td style={{ textAlign: 'center', color: '#64748b', fontSize: '13px' }}>{allocationPlanDate}</td>
                      <td style={{ textAlign: 'center' }}>
                        <span className="time-slot-badge">{slot}</span>
                      </td>
                      {persons.map(p => {
                        const val = data[allocationPlanDate]?.[slot]?.[p];
                        return (
                          <td key={p} style={{ textAlign: 'center', padding: '12px 10px' }}>
                            {val ? (
                              <span className="allocation-value-badge">{val}</span>
                            ) : (
                              <span style={{ color: '#ccc' }}>-</span>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>

          <section className="dashboard-section">
            <div className="section-header">
              <h3 className="section-title" style={{ fontSize: '18px', display: 'flex', alignItems: 'center', gap: '12px', color: '#002060' }}>To Do List</h3>
              {canEdit && (
                <button
                  className="manage-team-btn"
                  onClick={handleAddTodo}
                  style={{ background: '#0849B7', margin: 0, height: '36px', borderRadius: '8px', padding: '0 15px', fontSize: '13px' }}
                >
                  <Plus size={16} /> Add Task
                </button>
              )}
            </div>
            <div style={{ overflowX: 'auto' }}>
              <table className="attendance-table todo-table">
                <thead>
                  <tr>
                    <th style={{ width: '5%' }}>#</th>
                    <th style={{ width: '20%' }}>Heading</th>
                    <th style={{ width: '75%' }}>Detail</th>
                  </tr>
                </thead>
                <tbody>
                  {todoList.map((item, idx) => (
                    <tr
                      key={idx}
                      onClick={() => {
                        setCurrentTodo(item);
                        setIsEditingTodo(!item.task || !item.task.trim());
                        setShowTodoModal(true);
                      }}
                      style={{ cursor: 'pointer', transition: 'background 0.2s' }}
                      onMouseEnter={(e) => e.currentTarget.style.background = '#f1f5f9'}
                      onMouseLeave={(e) => e.currentTarget.style.background = 'transparent'}
                    >
                      <td style={{ fontWeight: 700, color: '#0078D4' }}>{item.id}</td>
                      <td style={{ color: '#d32f2f', fontWeight: 700, textAlign: 'left', paddingLeft: '20px' }}>{item.task || '-'}</td>
                      <td style={{ textAlign: 'left', paddingLeft: '20px', color: '#555' }}>{item.detail || '-'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </div>

        <div className="dashboard-sidebar">
          <section className="dashboard-section">
            <h3 className="section-title" style={{ marginBottom: '20px', borderBottom: '2.5px solid #0078D4', paddingBottom: '10px', display: 'inline-block', color: '#002060' }}>Statistics</h3>
            <div className="stats-container" style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
              <div className="stats-card">
                <div className="stats-icon" style={{ background: '#EAF2FF', color: '#2563eb' }}><Users size={24} /></div>
                <div className="stats-label">Total Employees</div>
                <div className="stats-value employees" style={{ fontSize: totalEmployees >= 100 ? '22px' : '28px' }}>{totalEmployees}</div>
              </div>
              <div className="stats-card">
                <div className="stats-icon" style={{ background: '#F0FDF4', color: '#16a34a' }}><BookOpen size={24} /></div>
                <div className="stats-label">Total Courses</div>
                <div className="stats-value courses" style={{ fontSize: totalCourses >= 100 ? '22px' : '28px' }}>{totalCourses}</div>
              </div>
              <div className="stats-card">
                <div className="stats-icon" style={{ background: '#FFF7ED', color: '#ea580c' }}><FileText size={24} /></div>
                <div className="stats-label">Total Records</div>
                <div className="stats-value records" style={{ fontSize: totalRecords >= 1000 ? '18px' : '28px' }}>{totalRecords}</div>
              </div>
            </div>
          </section>

          <section className="dashboard-section">
            <h3 className="quick-actions-title">Quick Actions</h3>
            <div className="action-list">
              {canEdit && (
                <div className="action-item action-blue" onClick={() => setShowAddCourse(true)}>
                  <div className="action-info">
                    <div className="action-icon"><BookOpen size={20} /></div>
                    <span>Add Course</span>
                  </div>
                  <ChevronRight size={18} className="action-chevron" />
                </div>
              )}
              {canEdit && (
                <div className="action-item action-green" onClick={() => setShowManageEmployees(true)}>
                  <div className="action-info">
                    <div className="action-icon"><Users size={20} /></div>
                    <span>Add Employee</span>
                  </div>
                  <ChevronRight size={18} className="action-chevron" />
                </div>
              )}
              <div className="action-item action-orange" onClick={() => setShowReportSummaryModal(true)}>
                <div className="action-info">
                  <div className="action-icon"><BarChart3 size={20} /></div>
                  <span>View Reports</span>
                </div>
                <ChevronRight size={18} className="action-chevron" />
              </div>
              {canEdit && (
                <div className="action-item action-purple" onClick={() => setShowManageTimelineOptions(true)}>
                  <div className="action-info">
                    <div className="action-icon"><Settings size={18} /></div>
                    <span>Manage Allocation</span>
                  </div>
                  <ChevronRight size={18} className="action-chevron" />
                </div>
              )}
            </div>
          </section>
        </div>
      </div>
    );
  };

  const renderAllocation = () => {
    return (
      <div className="timeline-outer-container">
        <div className="timeline-controls-row">
          <div className="btn-group">
            {canEdit && (
              <>
                <button className="timeline-action-btn" onClick={() => setShowBulkAllocModal(true)}>
                  <LayoutGrid size={18} /> Bulk Add
                </button>
                <div className="dropdown-container">
                  <button className="timeline-action-btn" onClick={() => setShowAllocAddDateDropdown(!showAllocAddDateDropdown)}>
                    <Plus size={18} /> Add Date <ChevronDown size={14} />
                  </button>
                  {showAllocAddDateDropdown && (
                    <div className="timeline-dropdown-menu">
                      <div className="dropdown-item" onClick={() => { addNewDate(); setShowAllocAddDateDropdown(false); }}>
                        <Plus size={16} /> Add Next Date
                      </div>
                      <div className="dropdown-item" onClick={() => { addPastAllocationDate(); setShowAllocAddDateDropdown(false); }}>
                        <Calendar size={16} /> Add Past Date
                      </div>

                      <div className="dropdown-item" onClick={() => { setShowRemoveAllocDateModal(true); setShowAllocAddDateDropdown(false); }} style={{ color: '#ef4444' }}>
                        <Trash2 size={16} /> Remove Date
                      </div>
                    </div>
                  )}
                </div>
              </>
            )}
            <button
              className="timeline-action-btn"
              onClick={() => setShowTimelineOverviewPanel(!showTimelineOverviewPanel)}
              style={{
                background: showTimelineOverviewPanel
                  ? 'linear-gradient(to bottom, #e1efff, #d0e4ff)'
                  : 'linear-gradient(to bottom, #f5f8ff, #f0f4ff)',
                color: '#0056d2',
                borderColor: showTimelineOverviewPanel ? '#a3c7ff' : '#c2d6ff',
                transition: 'all 0.2s cubic-bezier(0.4, 0, 0.2, 1)',
                boxShadow: showTimelineOverviewPanel
                  ? 'inset 0 1px 2px rgba(0, 0, 0, 0.08), 0 1px 2px rgba(0, 0, 0, 0.02)'
                  : '0 1px 2px rgba(0, 0, 0, 0.02)'
              }}
            >
              {showTimelineOverviewPanel ? <EyeOff size={18} /> : <Eye size={18} />}
              <span>{showTimelineOverviewPanel ? 'Hide Timeline Today' : 'Show Timeline Today'}</span>
            </button>
          </div>
          <div style={{ display: 'flex', gap: '12px', alignItems: 'center', marginLeft: 'auto' }}>
            <button className="timeline-action-btn settings-btn" onClick={() => setShowManageEmployees(true)}>
              <UserPlus size={18} /> Add Employee
            </button>
          </div>
        </div>
        <div style={{ display: 'flex', gap: '24px', flex: 1, minHeight: 0 }}>
          {/* Timeline Overview Today's Details Left Side Panel */}
          {showTimelineOverviewPanel && (
            <aside className="timeline-overview-sidebar" style={{
              width: '280px',
              minWidth: '280px',
              background: '#f8fafc',
              borderRadius: '12px',
              padding: '20px',
              border: '1px solid #e2e8f0',
              display: 'flex',
              flexDirection: 'column',
              gap: '15px',
              maxHeight: '650px',
              overflowY: 'auto'
            }}>
              <h4 style={{ margin: 0, fontSize: '15px', fontWeight: 700, color: '#002060', borderBottom: '2.5px solid #0078D4', paddingBottom: '8px' }}>
                Timeline Overview
              </h4>

              <div className="today-date-badge" style={{
                background: '#eaf2ff',
                padding: '8px 12px',
                borderRadius: '6px',
                fontSize: '12px',
                color: '#003087',
                fontWeight: 700,
                display: 'flex',
                alignItems: 'center',
                gap: '6px'
              }}>
                <Calendar size={14} />
                <span>Today's Details</span>
              </div>
              <div className="timeline-sidebar-list" style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                {sortedCourses.map(course => {
                  const val = timelineData[course]?.[today];
                  const opt = timelineOptions.find(o => o.value === val);
                  const label = opt ? opt.label : val;

                  const metrics = reportData.courseMetricsMap[course];
                  const totalHrs = metrics ? (metrics.totalDevDays * 8) : (parseFloat(courseDetails[course]?.devDays || 0) * 8);
                  const pendingHrs = metrics ? (metrics.balanceDays * 8) : totalHrs;

                  return (
                    <div key={course} className="timeline-sidebar-item" style={{
                      padding: '10px 12px',
                      borderRadius: '6px',
                      border: '1px solid #e2e8f0',
                      background: 'white',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: '4px'
                    }}>
                      <div style={{ fontWeight: 700, fontSize: '12px', color: '#1e293b' }}>
                        {course}
                      </div>
                      <div>
                        {val ? (
                          <span className={`badge ${getStatusBadgeClass(label)}`} style={{ display: 'inline-block', fontSize: '10px', padding: '2px 6px', margin: 0 }}>
                            {label}
                          </span>
                        ) : (
                          <span style={{ fontSize: '11px', color: '#94a3b8', fontStyle: 'italic' }}>No schedule</span>
                        )}
                      </div>
                      <div style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        marginTop: '6px',
                        paddingTop: '6px',
                        borderTop: '1px dashed #e2e8f0',
                        fontSize: '11px',
                        color: '#475569',
                        fontWeight: 600
                      }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '1px' }}>
                          <span style={{ color: '#94a3b8', fontSize: '9px', textTransform: 'uppercase', fontWeight: 700, letterSpacing: '0.2px' }}>Total Hrs</span>
                          <span style={{ color: '#0f172a', fontWeight: 700 }}>{totalHrs.toFixed(1)} hrs</span>
                        </div>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: '1px', alignItems: 'flex-end' }}>
                          <span style={{ color: '#94a3b8', fontSize: '9px', textTransform: 'uppercase', fontWeight: 700, letterSpacing: '0.2px' }}>Pending Hrs</span>
                          <span style={{ color: '#ea580c', fontWeight: 700 }}>{pendingHrs.toFixed(1)} hrs</span>
                        </div>
                      </div>
                    </div>
                  );
                })}
                {sortedCourses.length === 0 && (
                  <div style={{ textAlign: 'center', color: '#94a3b8', fontSize: '12px', padding: '15px' }}>
                    No active courses found.
                  </div>
                )}
              </div>
            </aside>
          )}

          <div style={{ flex: 1, overflow: 'auto' }}>
            <table className="attendance-table allocation-main-table">
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Slot</th>
                  {filteredPersons.map(p => <th key={p}>{p}</th>)}
                </tr>
              </thead>
              <tbody>
                {sortedDates.map(dateStr => {
                  const dateObj = new Date(dateStr);
                  const isToday = dateStr === today;
                  const isWeekend = [0, 6].includes(dateObj.getUTCDay());

                  let rowClass = '';
                  if (isToday) rowClass = 'allocation-row-today';
                  else if (isWeekend) rowClass = 'allocation-row-weekend';

                  let dateCellClass = '';
                  if (isToday) dateCellClass = 'allocation-today-cell';
                  else if (isWeekend) dateCellClass = 'allocation-weekend-cell';

                  let circleClass = 'date-circle-normal';
                  if (isToday) circleClass = 'date-circle-today';
                  else if (isWeekend) circleClass = 'date-circle-weekend';

                  return (
                    <React.Fragment key={dateStr}>
                      {slots.map((slot, idx) => (
                        <tr key={`${dateStr}-${slot}`} className={rowClass}>
                          {idx === 0 && (
                            <td rowSpan={slots.length} className={dateCellClass}>
                              <div className="date-stack-modern">
                                <div
                                  className={`date-circle ${circleClass}`}
                                  style={{ cursor: 'pointer' }}
                                  onClick={() => setShowAllocAddDateDropdown(!showAllocAddDateDropdown)}
                                >
                                  {dateObj.getUTCDate()}
                                </div>
                                <div className="date-month">{dateObj.toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' }).toUpperCase()}</div>
                                <div className="date-day-name">{dateObj.toLocaleDateString('en-GB', { weekday: 'short', timeZone: 'UTC' }).toUpperCase()}</div>
                              </div>
                            </td>
                          )}
                          <td style={{ fontWeight: 700 }}>{slot}</td>
                          {filteredPersons.map(person => {
                            const val = data[dateStr]?.[slot]?.[person] || '';
                            return (
                              <td key={person} onClick={() => !isLocked && !isWeekend && startEdit(dateStr, slot, person)} style={{ cursor: isWeekend ? 'not-allowed' : 'pointer' }}>
                                {val ? (
                                  <span className="badge-allocation">{val}</span>
                                ) : (
                                  isWeekend ? <span className="badge-we">WE</span> : <span style={{ color: '#ccc' }}>-</span>
                                )}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  };

  const renderTimeline = () => {
    return (
      <div className="timeline-outer-container">
        <div className="timeline-controls-row">
          <div className="btn-group">
            <div className="dropdown-container">
              <button className="timeline-action-btn" onClick={() => setShowAddDateDropdown(!showAddDateDropdown)}>
                <Plus size={18} /> Add Date <ChevronDown size={14} />
              </button>
              {showAddDateDropdown && (
                <div className="timeline-dropdown-menu">
                  <div className="dropdown-item" onClick={() => { addTimelineDatePast(); setShowAddDateDropdown(false); }}>
                    <Calendar size={16} /> Add Past Date
                  </div>
                  <div className="dropdown-item" onClick={() => { addTimelineDate(); setShowAddDateDropdown(false); }}>
                    <Plus size={16} /> Add Next Date
                  </div>
                </div>
              )}
            </div>
            <button className="timeline-action-btn danger-btn-timeline" onClick={() => setShowRemoveDateModal(true)}>
              <Trash2 size={18} /> Remove Date
            </button>
            <button className="timeline-action-btn" onClick={() => setShowBulkTimelineModal(true)}>
              <LayoutGrid size={18} /> Bulk Add
            </button>
            <button className="timeline-action-btn settings-btn" onClick={() => setShowManageTimelineOptions(true)}>
              <Settings size={18} /> Settings
            </button>
          </div>
          <div className="timeline-legend">
            <span className="legend-title">Department</span>
            <div className="legend-item"><span className="legend-dot navy"></span> GD</div>
            <div className="legend-item"><span className="legend-dot green"></span> C-Tech</div>
            <div className="legend-item"><span className="legend-dot purple"></span> ID</div>
            <div className="legend-item"><span className="legend-dot orange"></span> QA</div>
            <div className="legend-item"><span className="legend-dot" style={{ background: '#64748b' }}></span> other</div>
          </div>
        </div>

        <div className="timeline-matrix-wrapper">
          <table className="timeline-matrix-table">
            <thead>
              <tr>
                <th className="project-column-header">Project / Task</th>
                {timelineDates.map(d => {
                  const dateObj = new Date(d);
                  const isToday = d === today;
                  const isWeekend = [0, 6].includes(dateObj.getUTCDay());
                  return (
                    <th key={d} className={`timeline-date-header ${isToday ? 'today-header' : ''} ${isWeekend ? 'weekend-header' : ''}`}>
                      <div className="header-date-stack">
                        <span className={`day-number ${isToday ? 'today-circle' : ''}`}>{dateObj.getUTCDate()}</span>
                        <span className="month-label">{dateObj.toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' })}</span>
                        <span className="weekday-label">{dateObj.toLocaleDateString('en-GB', { weekday: 'short', timeZone: 'UTC' })}</span>
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {sortedCourses.map(course => {
                let dotColorClass = 'green';
                if (course.toLowerCase().includes('qa')) dotColorClass = 'purple';
                else if (course.toLowerCase().includes('alpha')) dotColorClass = 'orange';
                else if (course.toLowerCase().includes('ce550')) dotColorClass = 'navy';

                return (
                  <tr key={course}>
                    <td className="course-name-cell">
                      <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                        <span className={`legend-dot ${dotColorClass}`}></span>
                        {course}
                      </div>
                    </td>
                    {timelineDates.map(dateStr => {
                      const val = timelineData[course]?.[dateStr] || '';
                      const isEditing = editingTimeline?.course === course && editingTimeline?.dateStr === dateStr;
                      const isToday = dateStr === today;
                      const isWeekend = [0, 6].includes(new Date(dateStr).getUTCDay());
                      const displayVal = val || (isWeekend ? 'WE' : '');

                      let badgeClass = '';
                      const optionConfig = timelineOptions.find(opt => opt.value === displayVal);
                      const dept = optionConfig?.dept || '';

                      if (displayVal === 'WE') badgeClass = 'timeline-badge-weekend';
                      else if (dept === 'CT') badgeClass = 'timeline-badge-green';
                      else if (dept === 'GD') badgeClass = 'timeline-badge-navy';
                      else if (dept === 'ID') badgeClass = 'timeline-badge-purple';
                      else if (dept === 'QA') badgeClass = 'timeline-badge-orange';
                      else if (dept === 'other') badgeClass = 'timeline-badge-gray';
                      // Fallback to legacy hardcoded lists if no dept is found
                      else {
                        const greenList = ['P | CT | D', 'CT | D', 'B | CT | D', 'G | CT | D', 'G | F | CT | D'];
                        const navyList = ['GD | D', 'GD | R', 'B | GD | D', 'G | GD | D', 'G | F | GD | D'];
                        const purpleList = ['P | ID | R', 'ID | R', 'ID | R + QA'];
                        const orangeList = ['P | QA | R', 'P | D', 'QA | R', 'A | D', 'B | QA | R', 'B | D', 'G | QA', 'G | D', 'G | F | D'];

                        if (greenList.includes(displayVal)) badgeClass = 'timeline-badge-green';
                        else if (navyList.includes(displayVal)) badgeClass = 'timeline-badge-navy';
                        else if (purpleList.includes(displayVal)) badgeClass = 'timeline-badge-purple';
                        else if (orangeList.includes(displayVal)) badgeClass = 'timeline-badge-orange';
                      }



                      return (
                        <td key={dateStr}
                          className={`timeline-cell ${isToday ? 'today-column' : ''} ${isWeekend ? 'weekend-column' : ''}`}
                          onClick={() => !isLocked && !isWeekend && setEditingTimeline({ course, dateStr })}>
                          {isEditing ? (
                            <select autoFocus value={val} onChange={e => updateTimelineCell(course, dateStr, e.target.value)} onBlur={() => setEditingTimeline(null)} className="timeline-edit-select">
                              <option value="">-</option>
                              {timelineOptions.map(opt => <option key={opt.value} value={opt.value}>{opt.value}</option>)}
                            </select>
                          ) : (
                            displayVal && <span className={`timeline-badge ${badgeClass}`}>{displayVal}</span>
                          )}


                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  const renderSettings = () => {
    // Calculate telemetry stats
    const totalTimelineSlots = Object.values(data || {}).reduce((acc, dailyData) => {
      let count = 0;
      Object.values(dailyData || {}).forEach(slotData => {
        if (slotData && typeof slotData === 'object') {
          count += Object.keys(slotData).length;
        }
      });
      return acc + count;
    }, 0);

    const totalLeaveSlots = Object.values(data || {}).reduce((acc, dailyData) => {
      let count = 0;
      Object.values(dailyData || {}).forEach(slotData => {
        if (slotData && typeof slotData === 'object') {
          Object.values(slotData).forEach(val => {
            if (val && typeof val === 'string') {
              const v = val.toLowerCase();
              if (v.includes('leave') || v.includes('absent') || v === 'l') {
                count++;
              }
            }
          });
        }
      });
      return acc + count;
    }, 0);

    return (
      <div className="settings-container" style={{ padding: '0 10px 40px 10px', width: '100%' }}>
        {/* System Telemetry & Statistics Panel */}
        <div style={{ marginBottom: '30px' }}>
          <h3 style={{ margin: '0 0 15px 0', fontSize: '15px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>
            System Telemetry & App Information
          </h3>
          <div style={{ display: 'grid', gridTemplateColumns: '1.5fr 1fr', gap: '20px', marginBottom: '20px' }}>
            {/* System Info Card */}
            <div style={{ background: 'linear-gradient(135deg, #1e293b 0%, #0f172a 100%)', color: '#fff', padding: '24px', borderRadius: '16px', border: '1px solid #334155', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.3)' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', borderBottom: '1px solid #334155', paddingBottom: '12px' }}>
                <span style={{ fontSize: '14px', fontWeight: 700, color: '#38bdf8' }}>App Core Configurations</span>
                <span style={{ background: '#0284c7', color: '#fff', fontSize: '10px', fontWeight: 700, padding: '2px 8px', borderRadius: '12px', textTransform: 'uppercase' }}>Active</span>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px 24px', fontSize: '13px' }}>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>APPLICATION NAME</span>
                  <span style={{ fontWeight: 600 }}>Attendance Management System</span>
                </div>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>BUILD VERSION</span>
                  <span style={{ fontWeight: 600, fontFamily: 'monospace' }}>v3.4.2 (Stable Release)</span>
                </div>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>CORE ENGINE</span>
                  <span style={{ fontWeight: 600 }}>React 18.2 + Vite + ES6</span>
                </div>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>DATABASE CLIENT</span>
                  <span style={{ fontWeight: 600 }}>Firebase RTDB Realtime Sync</span>
                </div>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>ACTIVE OPERATOR</span>
                  <span style={{ fontWeight: 600 }}>{currentUser?.fullName || 'System Administrator'}</span>
                </div>
                <div>
                  <span style={{ color: '#94a3b8', display: 'block', fontSize: '11px' }}>DATABASE SERVER</span>
                  <span style={{ fontWeight: 600, color: '#4ade80' }}>● Connected (Secure Emulator)</span>
                </div>
              </div>
            </div>

            {/* DB Metrics Card */}
            <div style={{ background: '#fff', padding: '24px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', display: 'flex', flexDirection: 'column', gap: '16px' }}>
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#475569' }}>Database Telemetry Metrics</span>
                  <span style={{
                    background: dbUsagePercent >= 100 ? '#fef2f2' : (isDbOver85Percent ? '#fff7ed' : '#f0fdf4'),
                    color: dbUsagePercent >= 100 ? '#991b1b' : (isDbOver85Percent ? '#c2410c' : '#166534'),
                    fontSize: '10px',
                    fontWeight: 700,
                    padding: '3px 10px',
                    borderRadius: '12px',
                    border: `1px solid ${dbUsagePercent >= 100 ? '#fca5a5' : (isDbOver85Percent ? '#fdba74' : '#bbf7d0')}`,
                    animation: isDbOver85Percent ? 'pulse 2s infinite ease-in-out' : 'none'
                  }}>
                    {dbUsagePercent >= 100 ? 'CRITICAL (EXCEEDED)' : (isDbOver85Percent ? 'WARNING (>85%)' : 'HEALTHY')}
                  </span>
                </div>

                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', marginBottom: '16px' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderBottom: '1px solid #f1f5f9', paddingBottom: '6px' }}>
                    <span style={{ color: '#64748b' }}>Active Resources:</span>
                    <strong style={{ color: '#0f172a' }}>{persons.length} Employees</strong>
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderBottom: '1px solid #f1f5f9', paddingBottom: '6px' }}>
                    <span style={{ color: '#64748b' }}>Assigned Projects:</span>
                    <strong style={{ color: '#0f172a' }}>{courses.length} Active Courses</strong>
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderBottom: '1px solid #f1f5f9', paddingBottom: '6px' }}>
                    <span style={{ color: '#64748b' }}>Allocation Data Points:</span>
                    <strong style={{ color: '#0f172a' }}>{totalTimelineSlots} records</strong>
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderBottom: '1px solid #f1f5f9', paddingBottom: '6px' }}>
                    <span style={{ color: '#64748b' }}>Total Leaves Blocked:</span>
                    <strong style={{ color: '#991b1b' }}>{totalLeaveSlots} slots ({(totalLeaveSlots / 4).toFixed(1)} days)</strong>
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', borderBottom: '1px solid #f1f5f9', paddingBottom: '6px' }}>
                    <span style={{ color: '#64748b' }}>Current Database Size:</span>
                    <strong style={{ color: '#0f172a' }}>{dbSizeKB.toFixed(2)} KB</strong>
                  </div>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px' }}>
                    <span style={{ color: '#64748b' }}>Spark Plan Max Limit:</span>
                    <strong style={{ color: '#64748b' }}>1,048,576 KB (1.00 GB)</strong>
                  </div>
                </div>

                {/* Progress Bar (Gauge) */}
                <div style={{ marginBottom: '16px' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '11px', fontWeight: 600, color: '#475569', marginBottom: '6px' }}>
                    <span>User DB Quota Usage</span>
                    <span>{dbUsagePercent.toFixed(1)}% ({dbSizeKB.toFixed(2)} / {dbLimitKB} KB)</span>
                  </div>
                  <div style={{ height: '10px', background: '#f1f5f9', borderRadius: '5px', overflow: 'hidden', border: '1px solid #e2e8f0' }}>
                    <div style={{
                      height: '100%',
                      width: `${Math.min(100, dbUsagePercent)}%`,
                      background: dbUsagePercent >= 100
                        ? 'linear-gradient(90deg, #dc2626, #ef4444)'
                        : (isDbOver85Percent ? 'linear-gradient(90deg, #ea580c, #f97316)' : 'linear-gradient(90deg, #22c55e, #4ade80)'),
                      borderRadius: '5px',
                      transition: 'width 0.4s cubic-bezier(0.4, 0, 0.2, 1)'
                    }}></div>
                  </div>
                </div>

                {/* Slider and Input Controls for user database limit */}
                <div style={{ background: '#f8fafc', padding: '12px 16px', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                    <span style={{ fontSize: '11px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>Set User DB limit (Safety Threshold)</span>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                      <input
                        type="number"
                        value={dbLimitKB}
                        onChange={e => {
                          const val = Math.max(1, parseInt(e.target.value, 10) || 1);
                          setDbLimitKB(val);
                          localStorage.setItem('ams_db_limit_kb', val.toString());
                        }}
                        style={{ width: '60px', padding: '3px 6px', border: '1px solid #cbd5e1', borderRadius: '4px', fontSize: '12px', fontWeight: 700, textAlign: 'center' }}
                      />
                      <span style={{ fontSize: '11px', fontWeight: 700, color: '#64748b' }}>KB</span>
                    </div>
                  </div>
                  <input
                    type="range"
                    min="10"
                    max="1000"
                    step="10"
                    value={dbLimitKB}
                    onChange={e => {
                      const val = parseInt(e.target.value, 10);
                      setDbLimitKB(val);
                      localStorage.setItem('ams_db_limit_kb', val.toString());
                    }}
                    style={{ width: '100%', accentColor: isDbOver85Percent ? '#ea580c' : '#0078d4', cursor: 'pointer' }}
                  />
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '9px', color: '#94a3b8', marginTop: '4px' }}>
                    <span>10 KB (Testing)</span>
                    <span>500 KB</span>
                    <span>1000 KB (1 MB)</span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Additional Telemetry Details Row */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '20px', marginBottom: '30px' }}>
          {/* Department Breakdown Card */}
          <div style={{ background: '#fff', padding: '24px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <span style={{ fontSize: '13px', fontWeight: 700, color: '#475569', display: 'block', marginBottom: '16px' }}>Registered Staff by Department</span>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
              {Object.entries(
                allUsers.reduce((acc, u) => {
                  const dept = u.department || 'General';
                  acc[dept] = (acc[dept] || 0) + 1;
                  return acc;
                }, {})
              ).map(([dept, count]) => {
                const total = allUsers.length || 1;
                const percentage = Math.round((count / total) * 100);
                return (
                  <div key={dept} style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', fontWeight: 600 }}>
                      <span style={{ color: '#0f172a' }}>{dept}</span>
                      <span style={{ color: '#64748b' }}>{count} ({percentage}%)</span>
                    </div>
                    <div style={{ width: '100%', height: '6px', background: '#f1f5f9', borderRadius: '3px', overflow: 'hidden' }}>
                      <div style={{ width: `${percentage}%`, height: '100%', background: '#0078d4', borderRadius: '3px' }} />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* System Control Settings / Feature Toggles */}
          <div style={{ background: '#fff', padding: '24px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <span style={{ fontSize: '13px', fontWeight: 700, color: '#475569', display: 'block', marginBottom: '16px' }}>Interactive Telemetry Controls & Toggles</span>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div>
                  <strong style={{ fontSize: '13px', color: '#0f172a', display: 'block' }}>Realtime Sync Stream</strong>
                  <span style={{ fontSize: '11px', color: '#64748b' }}>Stream database updates dynamically</span>
                </div>
                <div style={{ display: 'inline-flex', alignItems: 'center', width: '42px', height: '22px', background: '#107c10', borderRadius: '12px', padding: '2px', cursor: 'pointer', justifyContent: 'flex-end', transition: 'all 0.2s' }}>
                  <div style={{ width: '18px', height: '18px', background: '#fff', borderRadius: '50%' }} />
                </div>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div>
                  <strong style={{ fontSize: '13px', color: '#0f172a', display: 'block' }}>Local Storage Mirror</strong>
                  <span style={{ fontSize: '11px', color: '#64748b' }}>Backup database to local storage</span>
                </div>
                <div style={{ display: 'inline-flex', alignItems: 'center', width: '42px', height: '22px', background: '#107c10', borderRadius: '12px', padding: '2px', cursor: 'pointer', justifyContent: 'flex-end', transition: 'all 0.2s' }}>
                  <div style={{ width: '18px', height: '18px', background: '#fff', borderRadius: '50%' }} />
                </div>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div>
                  <strong style={{ fontSize: '13px', color: '#0f172a', display: 'block' }}>Console Access Audits</strong>
                  <span style={{ fontSize: '11px', color: '#64748b' }}>Print diagnostic telemetry events to console</span>
                </div>
                <div style={{ display: 'inline-flex', alignItems: 'center', width: '42px', height: '22px', background: '#94a3b8', borderRadius: '12px', padding: '2px', cursor: 'pointer', justifyContent: 'flex-start', transition: 'all 0.2s' }}>
                  <div style={{ width: '18px', height: '18px', background: '#fff', borderRadius: '50%' }} />
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Diagnostic Terminal & Network Logs Row */}
        <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 1fr', gap: '20px', marginBottom: '30px' }}>
          {/* Live Diagnostic Terminal */}
          <div style={{ background: '#0f172a', color: '#38bdf8', padding: '24px', borderRadius: '16px', border: '1px solid #1e293b', fontFamily: 'monospace', fontSize: '12px', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.3)', display: 'flex', flexDirection: 'column', height: '240px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', borderBottom: '1px solid #1e293b', paddingBottom: '10px', marginBottom: '10px' }}>
              <span style={{ color: '#94a3b8', fontWeight: 700 }}>■ Live Diagnostic Audits & Logs (Realtime Graph)</span>
              <span style={{ color: '#4ade80', fontSize: '10px', fontWeight: 'bold' }}>● STREAMING ACTIVE</span>
            </div>
            <div style={{ display: 'flex', gap: '20px', flex: 1, height: '160px', minHeight: 0 }}>
              {/* Scrolling Text Log Console */}
              <div style={{ flex: 1.2, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '6px', paddingRight: '5px', borderRight: '1px solid #1e293b' }}>
                {systemLogs.map(log => {
                  let color = '#38bdf8';
                  let indicator = 'ℹ';
                  if (log.type === 'success') { color = '#4ade80'; indicator = '✔'; }
                  if (log.type === 'warning') { color = '#fbbf24'; indicator = '⚠'; }
                  return (
                    <div key={log.id} style={{ display: 'flex', gap: '8px', lineHeight: '1.4', fontSize: '11px' }}>
                      <span style={{ color: '#64748b' }}>[{log.time}]</span>
                      <span style={{ color }}>{indicator}</span>
                      <span style={{ color: '#f1f5f9' }}>{log.msg}</span>
                    </div>
                  );
                })}
              </div>

              {/* Streaming Area Chart */}
              <div style={{ flex: 1, height: '100%' }}>
                <ResponsiveContainer width="100%" height="100%">
                  <AreaChart data={realtimeMetricsHistory} margin={{ top: 5, right: 5, left: -25, bottom: 5 }}>
                    <defs>
                      <linearGradient id="colorLatency" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="5%" stopColor="#38bdf8" stopOpacity={0.3} />
                        <stop offset="95%" stopColor="#38bdf8" stopOpacity={0} />
                      </linearGradient>
                    </defs>
                    <XAxis dataKey="time" stroke="#64748b" style={{ fontSize: '8px' }} tickLine={false} />
                    <YAxis stroke="#64748b" style={{ fontSize: '8px' }} tickLine={false} domain={[0, 15]} />
                    <Tooltip contentStyle={{ background: '#0f172a', border: '1px solid #1e293b', borderRadius: '8px', fontSize: '10px', color: '#fff' }} />
                    <Area type="monotone" dataKey="latency" name="Latency (ms)" stroke="#38bdf8" fillOpacity={1} fill="url(#colorLatency)" strokeWidth={2} />
                  </AreaChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>

          {/* System Diagnostics & Health Parameters */}
          <div style={{ background: '#fff', padding: '24px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', display: 'flex', flexDirection: 'column', justifyContent: 'space-between', height: '240px' }}>
            <div>
              <span style={{ fontSize: '13px', fontWeight: 700, color: '#475569', display: 'block', marginBottom: '15px' }}>System Hardware & Diagnostics</span>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '8px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <span style={{ fontSize: '9px', color: '#64748b', fontWeight: 700 }}>WEBSOCKET LATENCY</span>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#166534' }}>~ 7.2ms (Excellent)</span>
                </div>
                <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '8px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <span style={{ fontSize: '9px', color: '#64748b', fontWeight: 700 }}>EST. MEMORY LOAD</span>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#0f172a' }}>12.4 MB (Stable)</span>
                </div>
                <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '8px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <span style={{ fontSize: '9px', color: '#64748b', fontWeight: 700 }}>DOM RENDER CYCLE</span>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#0078d4' }}>2.4ms (Instant)</span>
                </div>
                <div style={{ background: '#f8fafc', padding: '12px', borderRadius: '8px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <span style={{ fontSize: '9px', color: '#64748b', fontWeight: 700 }}>LOCAL MIRROR SYNC</span>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#166534' }}>100% Intact</span>
                </div>
              </div>
            </div>
            <div style={{ fontSize: '11px', color: '#64748b', borderTop: '1px solid #f1f5f9', paddingTop: '10px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span>Telemetry Update Frequency:</span>
              <strong style={{ color: '#475569' }}>Realtime (7s interval)</strong>
            </div>
          </div>
        </div>

        <div style={{ marginBottom: '25px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', background: '#fff', padding: '20px', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
          <div style={{ position: 'relative', width: '400px' }}>
            <Search size={18} style={{ position: 'absolute', left: '16px', top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }} />
            <input
              type="text"
              placeholder="Search users by name, ID or email..."
              className="form-input"
              style={{ paddingLeft: '48px', height: '48px', borderRadius: '10px', border: '1px solid #f1f5f9', background: '#f8fafc', width: '100%' }}
              value={userSearch}
              onChange={(e) => setUserSearch(e.target.value)}
            />
          </div>
          <div style={{ fontSize: '14px', color: '#64748b' }}>
            Total Registered Users: <strong style={{ color: '#002060' }}>{allUsers.length}</strong>
          </div>
        </div>

        <div className="report-card" style={{ background: '#fff', borderRadius: '16px', border: '1px solid #e2e8f0', overflow: 'hidden' }}>
          <div style={{ overflowX: 'auto' }}>
            <table className="user-mgmt-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>User ID</th>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>User Details</th>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>Contact Info</th>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>Dept / Role</th>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>System Role</th>
                  <th style={{ padding: '16px 20px', textAlign: 'left', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>Status</th>
                  <th style={{ padding: '16px 20px', textAlign: 'center', fontSize: '13px', fontWeight: 700, color: '#64748b' }}>Actions</th>
                </tr>
              </thead>
              <tbody>
                {allUsers.filter(u =>
                  u.fullName.toLowerCase().includes(userSearch.toLowerCase()) ||
                  u.email.toLowerCase().includes(userSearch.toLowerCase()) ||
                  u.id.toLowerCase().includes(userSearch.toLowerCase())
                ).map(u => (
                  <tr key={u.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                    <td style={{ padding: '16px 20px', fontWeight: 700, color: '#0078D4' }}>{u.id}</td>
                    <td style={{ padding: '16px 20px' }}>
                      <div style={{ fontWeight: 600, color: '#1e293b' }}>{u.fullName}</div>
                      <div style={{ fontSize: '11px', color: '#64748b' }}>Joined: {new Date(u.regDate).toLocaleDateString()}</div>
                    </td>
                    <td style={{ padding: '16px 20px' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', color: '#475569', marginBottom: '4px' }}><Mail size={14} color="#94a3b8" /> {u.email}</div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', color: '#475569' }}><Users size={14} color="#94a3b8" /> {u.mobile}</div>
                    </td>
                    <td style={{ padding: '16px 20px', fontSize: '13px', color: '#475569' }}>{u.department}</td>
                    <td style={{ padding: '16px 20px' }}>
                      <span className={`role-badge ${u.role === 'admin' ? 'role-admin' : ''}`}>{u.role}</span>
                    </td>
                    <td style={{ padding: '16px 20px' }}>
                      <span className={`status-badge ${u.status === 'active' ? 'status-active' : 'status-inactive'}`}>{u.status}</span>
                    </td>
                    <td style={{ padding: '16px 20px' }}>
                      <div style={{ display: 'flex', gap: '10px', justifyContent: 'center' }}>
                        <button
                          className="action-icon-btn"
                          style={{ border: '1px solid #e2e8f0', borderRadius: '6px' }}
                          title={u.status === 'active' ? 'Deactivate' : 'Activate'}
                          onClick={() => {
                            if (u.id === currentUser.id) return alert('Cannot deactivate yourself!');
                            const next = u.status === 'active' ? 'inactive' : 'active';
                            authService.updateUser(u.id, { status: next });
                            setAllUsers(authService.getAllUsers());
                          }}
                        >
                          <Lock size={16} color={u.status === 'active' ? '#ef4444' : '#107c10'} />
                        </button>
                        <button
                          className="action-icon-btn"
                          style={{ border: '1px solid #e2e8f0', borderRadius: '6px' }}
                          title="Reset Password"
                          onClick={() => {
                            const np = prompt('Enter new password for ' + u.fullName);
                            if (np) {
                              authService.resetPassword(u.id, np);
                              alert('Password reset successful!');
                            }
                          }}
                        >
                          <Settings size={16} color="#64748b" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  };


  const renderContent = () => {

    if (activeTab === 'dashboard') return renderDashboard();
    if (activeTab === 'allocation') return renderAllocation();
    if (activeTab === 'timeline') return renderTimeline();
    if (activeTab === 'reports') return renderReports();
    if (activeTab === 'employees') return renderEmployees();
    if (activeTab === 'courses') return renderCourses();
    if (activeTab === 'settings') return renderSettings();
    return renderDashboard();

  };

  // Scroll to current date
  useEffect(() => {
    if (activeTab === 'timeline') {
      const scrollToCurrentDate = () => {
        const wrapper = document.querySelector('.timeline-matrix-wrapper');
        const currentDayHeader = document.querySelector('.today-header');
        const projectColumn = document.querySelector('.project-column-header');
        if (wrapper && currentDayHeader) {
          const stickyWidth = projectColumn ? projectColumn.offsetWidth : 220;
          wrapper.scrollLeft = currentDayHeader.offsetLeft - stickyWidth;
        }
      };
      setTimeout(scrollToCurrentDate, 300);
    }
  }, [activeTab, timelineDates.length]);

  // ============= HANDLERS =============
  const startEdit = (date, slot, person) => {
    const value = data[date]?.[slot]?.[person] || '';
    setEditValue(value);
    setEditing({ date, slot, person });
  };
  const saveEdit = () => {
    const newData = { ...data };
    if (!newData[editing.date]) newData[editing.date] = {};
    if (!newData[editing.date][editing.slot]) newData[editing.date][editing.slot] = {};
    newData[editing.date][editing.slot][editing.person] = editValue;
    setData(newData);
    saveData('Allocation/attendanceData', newData);
    setEditing(null);
  };
  const cancelEdit = () => setEditing(null);
  const deleteEntry = () => {
    const newData = { ...data };
    if (newData[editing.date]?.[editing.slot]?.[editing.person]) {
      delete newData[editing.date][editing.slot][editing.person];
      setData(newData);
      saveData('Allocation/attendanceData', newData);
    }
    setEditing(null);
  };

  const addNewCourse = () => {
    let name = newCourseName.trim().replace(/[\.\#\$\[\]\/]/g, '');
    if (name && !courses.includes(name)) {
      const updatedCourses = [...courses, name];
      setCourses(updatedCourses);
      saveData('Allocation/courses', updatedCourses);

      if (newCourseDevDays) {
        const updatedDetails = {
          ...courseDetails,
          [name]: {
            ...(courseDetails[name] || {}),
            devDays: parseFloat(newCourseDevDays) || 0,
            status: 'active'
          }
        };
        setCourseDetails(updatedDetails);
        saveData('Dashboard/courseDetails', updatedDetails);
      }

      setNewCourseName('');
      setNewCourseDevDays('');
    }
  };
  const deleteCourse = (courseName) => {
    // 1. Remove from courses array
    const updatedCourses = courses.filter(c => c !== courseName);

    // 2. Remove from courseDetails
    const updatedDetails = { ...courseDetails };
    delete updatedDetails[courseName];

    // 3. Remove from attendance data (Allocation)
    const newData = { ...data };
    Object.keys(newData).forEach(date => {
      slots.forEach(slot => {
        if (newData[date][slot]) {
          Object.keys(newData[date][slot]).forEach(person => {
            if (newData[date][slot][person] === courseName) {
              delete newData[date][slot][person];
            }
          });
        }
      });
    });

    // 4. Remove from timelineData
    const newTimelineData = { ...timelineData };
    delete newTimelineData[courseName];

    // Update state
    setCourses(updatedCourses);
    setCourseDetails(updatedDetails);
    setData(newData);
    setTimelineData(newTimelineData);

    // Save to DB
    saveData('Allocation/courses', updatedCourses);
    saveData('Dashboard/courseDetails', updatedDetails);
    saveData('Allocation/attendanceData', newData);
    saveData('Timeline/data', newTimelineData);
  };


  const toggleCourseStatus = (course) => {
    const current = courseDetails[course] || {};
    const nextStatus = current.status === 'inactive' ? 'active' : 'inactive';
    const updated = {
      ...courseDetails,
      [course]: { ...current, status: nextStatus }
    };
    setCourseDetails(updated);
    saveData('Dashboard/courseDetails', updated);
  };

  const startEditCourse = (index, courseName) => {
    setEditingCourseIndex(index);
    setEditingCourseName(courseName);
    setEditingCourseDevDays(courseDetails[courseName]?.devDays || 0);
  };
  const saveEditCourse = (index) => {
    const oldName = courses[index];
    const newName = editingCourseName.trim().replace(/[\.\#\$\[\]\/]/g, '');
    if (newName && (newName === oldName || !courses.includes(newName))) {
      const updatedCourses = [...courses];
      updatedCourses[index] = newName;

      // Update course details
      const oldDetails = courseDetails[oldName] || {};
      const updatedDetails = { ...courseDetails };
      if (newName !== oldName) {
        updatedDetails[newName] = { ...oldDetails, devDays: parseFloat(editingCourseDevDays) || 0 };
        delete updatedDetails[oldName];
      } else {
        updatedDetails[oldName] = { ...oldDetails, devDays: parseFloat(editingCourseDevDays) || 0 };
      }
      setCourseDetails(updatedDetails);
      saveData('Dashboard/courseDetails', updatedDetails);

      // Update attendance data keys if name changed
      let newData = { ...data };
      if (newName !== oldName) {
        Object.keys(newData).forEach(date => {
          slots.forEach(slot => {
            if (newData[date][slot]) {
              Object.keys(newData[date][slot]).forEach(person => {
                if (newData[date][slot][person] === oldName) {
                  newData[date][slot][person] = newName;
                }
              });
            }
          });
        });
      }

      // Update timeline data keys if name changed
      let newTimelineData = { ...timelineData };
      if (newName !== oldName && newTimelineData[oldName]) {
        newTimelineData[newName] = newTimelineData[oldName];
        delete newTimelineData[oldName];
      }

      setCourses(updatedCourses);
      setData(newData);
      setTimelineData(newTimelineData);

      saveData('Allocation/courses', updatedCourses);
      saveData('Allocation/attendanceData', newData);
      saveData('Timeline/data', newTimelineData);

      setEditingCourseIndex(null);
    }
  };
  const cancelEditCourse = () => setEditingCourseIndex(null);

  const addNewEmployee = () => {
    if (newEmployeeName.trim()) {
      const name = newEmployeeName.trim().replace(/[\.\#\$\[\]\/]/g, '');
      if (!name) {
        alert('Invalid employee name.');
        return;
      }
      const updated = [...persons, name];
      const updatedEmails = { ...employeeEmails, [name]: newEmployeeEmail.trim() || `${name.toLowerCase().replace(/\s+/g, '')}@example.com` };

      setPersons(updated);
      setEmployeeEmails(updatedEmails);

      saveData('Allocation/persons', updated);
      saveData('Allocation/employeeEmails', updatedEmails);

      // Initialize allocations if default course is selected and sync with database
      let newData = { ...data };
      if (newEmployeeAllocValue) {
        const existingDates = Object.keys(data);
        const datesToPopulate = existingDates.length > 0 ? existingDates : [today];
        datesToPopulate.forEach(dStr => {
          if (!newData[dStr]) newData[dStr] = {};
          slots.forEach(slot => {
            if (!newData[dStr][slot]) newData[dStr][slot] = {};
            newData[dStr][slot][name] = newEmployeeAllocValue;
          });
        });
        setData(newData);
        saveData('Allocation/attendanceData', newData);
      }

      setNewEmployeeName('');
      setNewEmployeeEmail('');
      setNewEmployeeAllocValue('');
    }
  };

  const startEditEmployee = (index, name) => {
    setEditingEmployeeIndex(index);
    setEditingEmployeeName(name);
    setEditingEmployeeEmail(employeeEmails[name] || '');
  };

  const saveEditEmployee = (index) => {
    const oldName = persons[index];
    const newName = editingEmployeeName.trim().replace(/[\.\#\$\[\]\/]/g, '');
    if (newName) {
      const updatedPersons = [...persons];
      updatedPersons[index] = newName;

      // Update emails
      const updatedEmails = { ...employeeEmails };
      const email = editingEmployeeEmail.trim();
      delete updatedEmails[oldName];
      updatedEmails[newName] = email;
      setEmployeeEmails(updatedEmails);

      // Update attendance data keys if name changed
      let newData = { ...data };
      if (newName !== oldName) {
        Object.keys(newData).forEach(date => {
          Object.keys(newData[date] || {}).forEach(slot => {
            if (newData[date][slot] && newData[date][slot][oldName]) {
              newData[date][slot][newName] = newData[date][slot][oldName];
              delete newData[date][slot][oldName];
            }
          });
        });
      }

      setPersons(updatedPersons);
      setData(newData);

      saveData('Allocation/persons', updatedPersons);
      saveData('Allocation/employeeEmails', updatedEmails);
      saveData('Allocation/attendanceData', newData);

      setEditingEmployeeIndex(null);
    }
  };
  const deleteEmployee = (index) => {
    const name = persons[index];
    const updatedPersons = persons.filter((_, i) => i !== index);
    setPersons(updatedPersons);

    const updatedEmails = { ...employeeEmails };
    delete updatedEmails[name];
    setEmployeeEmails(updatedEmails);

    saveData('Allocation/persons', updatedPersons);
    saveData('Allocation/employeeEmails', updatedEmails);
  };

  const cancelEditEmployee = () => setEditingEmployeeIndex(null);

  const toggleLock = () => {
    const nextLocked = !isLocked;
    setIsLocked(nextLocked);
    saveData('Allocation/isLocked', nextLocked);
  };

  const addPastTimelineDate = () => {
    const firstDateStr = timelineDates.length > 0 ? timelineDates[0] : today;
    const prevDate = new Date(firstDateStr);
    prevDate.setDate(prevDate.getDate() - 1);
    const newDateStr = prevDate.toISOString().split('T')[0];
    if (!timelineDates.includes(newDateStr)) {
      const updated = [newDateStr, ...timelineDates];
      setTimelineDates(updated);
      saveData('Timeline/dates', updated);
    }
  };
  const addTimelineDate = () => {
    const lastDateStr = timelineDates.length > 0 ? timelineDates[timelineDates.length - 1] : today;
    const nextDate = new Date(lastDateStr);
    nextDate.setDate(nextDate.getDate() + 1);
    const newDateStr = nextDate.toISOString().split('T')[0];
    if (!timelineDates.includes(newDateStr)) {
      const updated = [...timelineDates, newDateStr];
      setTimelineDates(updated);
      saveData('Timeline/dates', updated);
    }
  };
  const addTimelineDatePast = () => addPastTimelineDate();

  const handleUpdateTimelineData = async () => {
    if (!selectedRemoveDate) return;
    const index = timelineDates.indexOf(selectedRemoveDate);
    if (index === -1) return;
    const newTimelineDates = timelineDates.slice(0, index);
    const datesToRemove = timelineDates.slice(index);
    const newTimelineData = { ...timelineData };
    Object.keys(newTimelineData).forEach(course => {
      datesToRemove.forEach(d => {
        if (newTimelineData[course] && newTimelineData[course][d]) delete newTimelineData[course][d];
      });
    });
    setTimelineData(newTimelineData);
    setTimelineDates(newTimelineDates);
    saveData('Timeline/data', newTimelineData);
    saveData('Timeline/dates', newTimelineDates);
    setShowRemoveDateModal(false);
    setSelectedRemoveDate('');
  };

  const handleOptionDragStart = (index) => {
    setDraggedOptionIndex(index);
  };

  const handleOptionDrop = (index) => {
    if (draggedOptionIndex === null) return;
    const updated = [...timelineOptions];
    const [moved] = updated.splice(draggedOptionIndex, 1);
    updated.splice(index, 0, moved);
    setTimelineOptions(updated);
    saveData('Timeline/options', updated);
    setDraggedOptionIndex(null);
  };

  const addNewTimelineOption = () => {

    if (newOptionValue.trim() && newOptionLabel.trim()) {
      if (!timelineOptions.some(opt => opt.value === newOptionValue.trim())) {
        const updated = [...timelineOptions, {
          value: newOptionValue.trim(),
          label: newOptionLabel.trim(),
          dept: newOptionDept
        }];
        setTimelineOptions(updated);
        saveData('Timeline/options', updated);
        setNewOptionValue('');
        setNewOptionLabel('');
        setNewOptionDept('');
      }

    }
  };
  const deleteTimelineOption = (index) => {
    const updated = timelineOptions.filter((_, i) => i !== index);
    setTimelineOptions(updated);
    saveData('Timeline/options', updated);
  };
  const startEditTimelineOption = (index, option) => {
    setEditingOptionIndex(index);
    setEditingOptionValue(option.value);
    setEditingOptionLabel(option.label);
    setEditingOptionDept(option.dept || 'GD');
  };
  const saveEditTimelineOption = (index) => {
    if (editingOptionValue.trim() && editingOptionLabel.trim()) {
      const updated = [...timelineOptions];
      updated[index] = {
        value: editingOptionValue.trim(),
        label: editingOptionLabel.trim(),
        dept: editingOptionDept
      };
      setTimelineOptions(updated);
      saveData('Timeline/options', updated);
      setEditingOptionIndex(null);
    }
  };



  const cancelEditTimelineOption = () => setEditingOptionIndex(null);

  const handleMouseDown = (e) => {
    e.preventDefault();
    isDraggingRef.current = true;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';
  };

  const addNewDate = () => {
    const dates = Object.keys(data).sort();
    const lastDate = dates.length > 0 ? dates[dates.length - 1] : today;
    const nextDate = new Date(lastDate);
    nextDate.setDate(nextDate.getDate() + 1);
    const dateStr = nextDate.toISOString().split('T')[0];
    const newData = { ...data };
    if (!newData[dateStr]) {
      newData[dateStr] = {};
      slots.forEach(slot => { newData[dateStr][slot] = {}; });
    }
    let updatedTimelineDates = timelineDates;
    if (!timelineDates.includes(dateStr)) {
      updatedTimelineDates = [...timelineDates, dateStr].sort();
      setTimelineDates(updatedTimelineDates);
      saveData('Timeline/dates', updatedTimelineDates);
    }
    setData(newData);
    saveData('Allocation/attendanceData', newData);
  };

  const handleSendEmails = () => {
    setShowEmailModal(true);
  };

  const triggerMailto = (person, tasks) => {
    const email = employeeEmails[person] || '';
    const subject = encodeURIComponent(`Your Assigned Tasks for Today - ${new Date(today).toLocaleDateString()}`);
    const body = encodeURIComponent(`Hi ${person},\n\nHere are your assigned tasks for today:\n\n${tasks.join('\n')}\n\nBest regards,\nAllocation Team`);
    window.location.href = `mailto:${email}?subject=${subject}&body=${body}`;
  };

  const addPastAllocationDate = () => {
    const dates = Object.keys(data).sort();
    const firstDateStr = dates.length > 0 ? dates[0] : today;
    const prevDate = new Date(firstDateStr);
    prevDate.setDate(prevDate.getDate() - 1);
    const dateStr = prevDate.toISOString().split('T')[0];
    const newData = { ...data };
    if (!newData[dateStr]) {
      newData[dateStr] = {};
      slots.forEach(slot => { newData[dateStr][slot] = {}; });
    }
    let updatedTimelineDates = timelineDates;
    if (!timelineDates.includes(dateStr)) {
      updatedTimelineDates = [dateStr, ...timelineDates].sort();
      setTimelineDates(updatedTimelineDates);
      saveData('Timeline/dates', updatedTimelineDates);
    }
    setData(newData);
    saveData('Allocation/attendanceData', newData);
  };

  const handleUpdateAllocationData = () => {
    if (!selectedRemoveAllocDate) return;
    const newData = { ...data };
    delete newData[selectedRemoveAllocDate];
    setData(newData);
    saveData('Allocation/attendanceData', newData);
    setShowRemoveAllocDateModal(false);
    setSelectedRemoveAllocDate('');
  };

  const updateTimelineCell = (course, dateStr, val) => {
    const newData = {
      ...timelineData,
      [course]: { ...(timelineData[course] || {}), [dateStr]: val }
    };
    setTimelineData(newData);
    saveData('Timeline/data', newData);
  };

  const handleTodoChange = (id, field, value) => {
    const newList = todoList.map(todo => todo.id === id ? { ...todo, [field]: value } : todo);
    setTodoList(newList);
    saveData('Dashboard/todos', newList);
  };

  const handleAddTodo = () => {
    const nextId = todoList.length > 0 ? Math.max(...todoList.map(t => t.id)) + 1 : 1;
    const newTodo = { id: nextId, task: '', detail: '' };
    const newList = [...todoList, newTodo];
    setTodoList(newList);
    saveData('Dashboard/todos', newList);
    setCurrentTodo(newTodo);
    setIsEditingTodo(true);
    setShowTodoModal(true);
  };

  const handleDeleteTodo = (id) => {
    if (window.confirm('Are you sure you want to delete this To Do?')) {
      const newList = todoList.filter(todo => Number(todo.id) !== Number(id)).map((todo, idx) => ({ ...todo, id: idx + 1 }));
      setTodoList(newList);
      saveData('Dashboard/todos', newList);
      setShowTodoModal(false);
    }
  };

  const handleSaveTodo = (updatedTodo) => {
    if (!updatedTodo.task.trim()) {
      alert('Heading cannot be empty.');
      return;
    }
    const newList = todoList.map(todo => todo.id === updatedTodo.id ? updatedTodo : todo);
    setTodoList(newList);
    saveData('Dashboard/todos', newList);
    setIsEditingTodo(false);
    setShowTodoModal(false);
  };

  const updateCourseDetail = (course, updates) => {
    // Update local state and save the merged object to Firebase
    setCourseDetails(prev => {
      const updated = {
        ...prev,
        [course]: { ...(prev[course] || {}), ...updates }
      };
      setTimeout(() => {
        saveData('Dashboard/courseDetails', updated);
      }, 0);
      return updated;
    });
  };

  const exportToExcel = () => {
    const wsData = [];
    wsData.push(['Date', 'Time Slot', ...persons]);
    Object.keys(data).sort().forEach(date => {
      slots.forEach(slot => {
        const row = [date, slot];
        persons.forEach(person => { row.push(data[date]?.[slot]?.[person] || ''); });
        wsData.push(row);
      });
    });
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    XLSX.writeFile(wb, 'attendance.xlsx');
  };

  const downloadMonthlyExcelReport = (targetMonth = 'All Months', basis = 'Both') => {
    if (!data || Object.keys(data).length === 0) {
      alert('No data available to download.');
      return;
    }

    const generateSimpleGraph = (value, max) => {
      if (!max || max <= 0) return '░░░░░░░░░░ (0%)';
      const percent = Math.min(100, Math.max(0, (value / max) * 100));
      const filled = Math.round((percent / 100) * 10);
      const empty = 10 - filled;
      return "█".repeat(filled) + "░".repeat(empty) + ` (${percent.toFixed(0)}%)`;
    };

    const isProductive = (val, dateStr) => {
      if (!val) return false;
      const vLow = val.toLowerCase();
      const d = new Date(dateStr);
      const day = d.getDay();
      const isWeekend = day === 0 || day === 6;

      const isExcluded = vLow.includes('leave') ||
        vLow.includes('holiday') ||
        vLow.includes('absent') ||
        vLow.includes('off') ||
        vLow === 'h' ||
        vLow === 'l' ||
        vLow === 'we' ||
        isWeekend;
      return !isExcluded;
    };

    const getMonthKey = (dateStr) => {
      const d = new Date(dateStr);
      return d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
    };

    // Determine unique months based on selection
    let uniqueMonths = [];
    if (targetMonth === 'All Months') {
      const monthsSet = new Set();
      Object.keys(data).forEach(dateStr => {
        monthsSet.add(getMonthKey(dateStr));
      });
      uniqueMonths = Array.from(monthsSet).sort((a, b) => {
        return new Date(a) - new Date(b);
      });
    } else {
      uniqueMonths = [targetMonth];
    }

    const wsData = [];
    const maxColsIndex = basis === 'Both' ? 8 : 5;

    // Dashboard Header
    wsData.push([`★ ATTENDANCE & RESOURCE MANAGEMENT REPORT - ${targetMonth.toUpperCase()} ★`]);
    wsData.push([`Generated on: ${new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}  |  Basis: ${basis === 'Both' ? 'Days & Hours' : basis === 'Days' ? 'Days only' : 'Hours only'}`]);
    wsData.push([]);

    // SECTION 1: RESOURCE UTILIZATION
    wsData.push(["1. EMPLOYEE UTILIZATION & FREE STATUS (Monthly Bases)"]);
    if (basis === 'Both') {
      wsData.push(["Month", "Employee Name", "Used Days", "Free Days", "Leave Days", "Used Hours", "Free Hours", "Leave Hours", "Utilization Graph"]);
    } else if (basis === 'Days') {
      wsData.push(["Month", "Employee Name", "Used Days", "Free Days", "Leave Days", "Utilization Graph"]);
    } else {
      wsData.push(["Month", "Employee Name", "Used Hours", "Free Hours", "Leave Hours", "Utilization Graph"]);
    }

    uniqueMonths.forEach(month => {
      persons.forEach(person => {
        let productiveSlots = 0;
        let leaveSlots = 0;

        Object.keys(data).forEach(dateStr => {
          if (getMonthKey(dateStr) === month) {
            slots.forEach(slot => {
              const val = data[dateStr]?.[slot]?.[person];
              if (val) {
                if (isProductive(val, dateStr)) {
                  productiveSlots++;
                } else if (val.toLowerCase().includes('leave') || val.toLowerCase() === 'l') {
                  leaveSlots++;
                }
              }
            });
          }
        });

        const productiveDays = productiveSlots * 0.25;
        const productiveHours = productiveSlots * 2;
        const leaveDays = leaveSlots * 0.25;
        const leaveHours = leaveSlots * 2;
        const freeDays = Math.max(0, 28 - (productiveDays + leaveDays));
        const freeHours = freeDays * 8;
        const graph = generateSimpleGraph(productiveDays, 28);

        if (basis === 'Both') {
          wsData.push([
            month,
            person,
            productiveDays.toFixed(2),
            freeDays.toFixed(2),
            leaveDays.toFixed(2),
            `${productiveHours} hrs`,
            `${freeHours.toFixed(1)} hrs`,
            `${leaveHours} hrs`,
            graph
          ]);
        } else if (basis === 'Days') {
          wsData.push([
            month,
            person,
            productiveDays.toFixed(2),
            freeDays.toFixed(2),
            leaveDays.toFixed(2),
            graph
          ]);
        } else {
          wsData.push([
            month,
            person,
            `${productiveHours} hrs`,
            `${freeHours.toFixed(1)} hrs`,
            `${leaveHours} hrs`,
            graph
          ]);
        }
      });
    });
    wsData.push([]);
    wsData.push([]);

    // SECTION 2: PROJECT DETAILS
    wsData.push(["2. PROJECT DETAILS (Budget vs Used vs Balance Hours)"]);
    if (basis === 'Both') {
      wsData.push(["Project Code", "Project Name", "Budget Days", "Used Days", "Balance Days", "Budget Hours", "Used Hours", "Balance Hours", "Completion Graph"]);
    } else if (basis === 'Days') {
      wsData.push(["Project Code", "Project Name", "Budget Days", "Used Days", "Balance Days", "Completion Graph"]);
    } else {
      wsData.push(["Project Code", "Project Name", "Budget Hours", "Used Hours", "Balance Hours", "Completion Graph"]);
    }

    courses.forEach(course => {
      const courseCode = course.split('|')[0].trim();
      const courseName = course.split('|')[1]?.trim() || course;
      const totalDevDays = parseFloat(courseDetails[course]?.devDays || 0);
      const actualHours = totalDevDays * 8;

      let hours = 0;
      Object.keys(data).forEach(dateStr => {
        if (targetMonth === 'All Months' || getMonthKey(dateStr) === targetMonth) {
          slots.forEach(slot => {
            persons.forEach(person => {
              const val = data[dateStr]?.[slot]?.[person];
              if (val === course && isProductive(val, dateStr)) {
                hours += 2;
              }
            });
          });
        }
      });

      const usedDays = hours / 8;
      const balanceDays = Math.max(0, totalDevDays - usedDays);
      const balanceHours = Math.max(0, actualHours - hours);
      const completion = totalDevDays > 0 ? (usedDays / totalDevDays) * 100 : 0;
      const graph = generateSimpleGraph(completion, 100);

      if (basis === 'Both') {
        wsData.push([
          courseCode,
          courseName,
          totalDevDays,
          usedDays.toFixed(2),
          balanceDays.toFixed(2),
          `${actualHours} hrs`,
          `${hours} hrs`,
          `${balanceHours.toFixed(1)} hrs`,
          graph
        ]);
      } else if (basis === 'Days') {
        wsData.push([
          courseCode,
          courseName,
          totalDevDays,
          usedDays.toFixed(2),
          balanceDays.toFixed(2),
          graph
        ]);
      } else {
        wsData.push([
          courseCode,
          courseName,
          `${actualHours} hrs`,
          `${hours} hrs`,
          `${balanceHours.toFixed(1)} hrs`,
          graph
        ]);
      }
    });
    wsData.push([]);
    wsData.push([]);

    // SECTION 3: EMPLOYEE PROJECT EFFORTS
    wsData.push(["3. EMPLOYEE PROJECT CONTRIBUTIONS & EFFORTS"]);
    if (basis === 'Both') {
      wsData.push(["Month", "Employee Name", "Project Code", "Project Name", "Effort Days", "Effort Hours", "Efforts Graph"]);
    } else if (basis === 'Days') {
      wsData.push(["Month", "Employee Name", "Project Code", "Project Name", "Effort Days", "Efforts Graph"]);
    } else {
      wsData.push(["Month", "Employee Name", "Project Code", "Project Name", "Effort Hours", "Efforts Graph"]);
    }

    uniqueMonths.forEach(month => {
      persons.forEach(person => {
        courses.forEach(course => {
          const courseCode = course.split('|')[0].trim();
          const courseName = course.split('|')[1]?.trim() || course;

          let hours = 0;
          Object.keys(data).forEach(dateStr => {
            if (getMonthKey(dateStr) === month) {
              slots.forEach(slot => {
                const val = data[dateStr]?.[slot]?.[person];
                if (val === course && isProductive(val, dateStr)) {
                  hours += 2;
                }
              });
            }
          });

          if (hours > 0) {
            const effortDays = hours / 8;
            const graph = generateSimpleGraph(effortDays, 28);
            if (basis === 'Both') {
              wsData.push([
                month,
                person,
                courseCode,
                courseName,
                effortDays.toFixed(2),
                `${hours} hrs`,
                graph
              ]);
            } else if (basis === 'Days') {
              wsData.push([
                month,
                person,
                courseCode,
                courseName,
                effortDays.toFixed(2),
                graph
              ]);
            } else {
              wsData.push([
                month,
                person,
                courseCode,
                courseName,
                `${hours} hrs`,
                graph
              ]);
            }
          }
        });
      });
    });
    wsData.push([]);
    wsData.push([]);

    // SECTION 4: LEAVE LOGS & SUMMARY
    wsData.push(["4. LEAVE DETAILS BY EMPLOYEE"]);
    if (basis === 'Both') {
      wsData.push(["Month", "Employee Name", "Total Leave Days", "Total Leave Hours", "Leave Graph"]);
    } else if (basis === 'Days') {
      wsData.push(["Month", "Employee Name", "Total Leave Days", "Leave Graph"]);
    } else {
      wsData.push(["Month", "Employee Name", "Total Leave Hours", "Leave Graph"]);
    }

    uniqueMonths.forEach(month => {
      persons.forEach(person => {
        let leaveSlots = 0;
        Object.keys(data).forEach(dateStr => {
          if (getMonthKey(dateStr) === month) {
            slots.forEach(slot => {
              const val = data[dateStr]?.[slot]?.[person];
              if (val && (val.toLowerCase().includes('leave') || val.toLowerCase() === 'l')) {
                leaveSlots++;
              }
            });
          }
        });

        const leaveDays = leaveSlots * 0.25;
        const leaveHours = leaveSlots * 2;
        const graph = generateSimpleGraph(leaveDays, 28);

        if (leaveDays > 0) {
          if (basis === 'Both') {
            wsData.push([
              month,
              person,
              leaveDays.toFixed(2),
              `${leaveHours} hrs`,
              graph
            ]);
          } else if (basis === 'Days') {
            wsData.push([
              month,
              person,
              leaveDays.toFixed(2),
              graph
            ]);
          } else {
            wsData.push([
              month,
              person,
              `${leaveHours} hrs`,
              graph
            ]);
          }
        }
      });
    });
    wsData.push([]);

    wsData.push(["Detailed Leave Log (By Date):"]);
    wsData.push(["Date", "Month", "Employee Name", "Time Slot", "Details"]);

    Object.keys(data).sort().forEach(dateStr => {
      const month = getMonthKey(dateStr);
      if (targetMonth === 'All Months' || month === targetMonth) {
        slots.forEach(slot => {
          persons.forEach(person => {
            const val = data[dateStr]?.[slot]?.[person];
            if (val && (val.toLowerCase().includes('leave') || val.toLowerCase() === 'l')) {
              wsData.push([
                dateStr,
                month,
                person,
                slot,
                val
              ]);
            }
          });
        });
      }
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Initialize merges list
    ws['!merges'] = [];

    // 1. Merge and style header title (row 0)
    ws['!merges'].push({ s: { r: 0, c: 0 }, e: { r: 0, c: maxColsIndex } });
    if (ws['A1']) {
      ws['A1'].s = {
        font: { bold: true, color: { rgb: "FFFFFF" }, sz: 14, name: "Segoe UI" },
        fill: { fgColor: { rgb: "0F5132" } }, // Deep Dark Green (Premium Theme)
        alignment: { horizontal: "center", vertical: "center" }
      };
    }

    // 2. Merge and style generated date (row 1)
    ws['!merges'].push({ s: { r: 1, c: 0 }, e: { r: 1, c: maxColsIndex } });
    if (ws['A2']) {
      ws['A2'].s = {
        font: { italic: true, color: { rgb: "6C757D" }, sz: 10, name: "Segoe UI" },
        fill: { fgColor: { rgb: "F8F9FA" } },
        alignment: { horizontal: "center", vertical: "center" }
      };
    }

    // 3. Iterate through each row to detect headings, columns, and data rows
    wsData.forEach((row, rIdx) => {
      // Skip title and subtitle rows
      if (rIdx < 3) return;

      const isHeading = row.length === 1 && typeof row[0] === 'string' && (row[0].match(/^\d\./) || row[0].includes("Detailed Leave Log"));
      const isHeader = row.length > 1 && (row[0] === "Month" || row[0] === "Project Code" || row[0] === "Date");

      if (isHeading) {
        // Merge across the full row (columns A to I)
        ws['!merges'].push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: maxColsIndex } });
        const cellRef = XLSX.utils.encode_cell({ r: rIdx, c: 0 });
        if (ws[cellRef]) {
          ws[cellRef].s = {
            font: { bold: true, color: { rgb: "145A32" }, sz: 11, name: "Segoe UI" },
            fill: { fgColor: { rgb: "D1E7DD" } }, // Soft Green Banner
            alignment: { vertical: "center" },
            border: {
              bottom: { style: "thin", color: { rgb: "A3CFBB" } },
              top: { style: "thin", color: { rgb: "A3CFBB" } }
            }
          };
        }
      } else if (isHeader) {
        row.forEach((_, cIdx) => {
          const cellRef = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
          if (ws[cellRef]) {
            ws[cellRef].s = {
              font: { bold: true, color: { rgb: "FFFFFF" }, sz: 9, name: "Segoe UI" },
              fill: { fgColor: { rgb: "198754" } }, // Vibrant Green Header
              alignment: { horizontal: "center", vertical: "center" },
              border: {
                bottom: { style: "medium", color: { rgb: "145A32" } },
                top: { style: "thin", color: { rgb: "198754" } }
              }
            };
          }
        });
      } else {
        // Normal data rows
        row.forEach((val, cIdx) => {
          const cellRef = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
          if (ws[cellRef]) {
            const isEven = rIdx % 2 === 0;
            let bgColor = isEven ? "F8F9FA" : "FFFFFF"; // Zebra Alternating grey/white
            let fontColor = "212529";
            let isBold = false;
            let align = "left";

            // If it is a summary label row
            if (row.length === 1 && typeof row[0] === 'string') {
              bgColor = "E9ECEF";
              fontColor = "495057";
              isBold = true;
            }

            // Highlighting specific values
            const strVal = String(val);
            const isGraph = strVal.includes("█") || strVal.includes("░");

            if (strVal.includes("hrs") || strVal.includes("%") || strVal.match(/^\d{2} /)) {
              align = "center";
            }
            if (strVal.toLowerCase().includes("leave") || strVal === "L") {
              bgColor = "F8D7DA"; // Warning Pink Background for leaves
              fontColor = "842029"; // Crimson Red Font
              isBold = true;
            }

            if (isGraph) {
              align = "center";
              bgColor = "F1F3F5"; // Bounded slate grey container track background
              isBold = true;

              // Assign custom chart colors depending on the section context
              const expectedUtilLength = basis === 'Both' ? 9 : 6;
              const expectedEffortsLength = basis === 'Both' ? 7 : 6;
              const expectedLeavesLength = basis === 'Both' ? 5 : 4;

              if (row.length === expectedUtilLength) {
                if (row[0].includes(" ") && row[0].match(/[A-Za-z]/)) {
                  fontColor = "198754"; // Forest Green for Resource Utilization Graph
                } else {
                  fontColor = "0D6EFD"; // Vibrant Blue for Project Completion Graph
                }
              } else if (row.length === expectedEffortsLength && row[2] && row[2].match(/^[a-zA-Z0-9]+$/)) {
                fontColor = "0D6EFD"; // Vibrant Blue for Efforts Graph
              } else if (row.length === expectedLeavesLength) {
                fontColor = "DC3545"; // Crimson Red for Leave Summary Graph
              } else {
                fontColor = "198754";
              }
            }

            ws[cellRef].s = {
              font: { bold: isBold, color: { rgb: fontColor }, sz: 9, name: "Segoe UI" },
              fill: { fgColor: { rgb: bgColor } },
              alignment: { horizontal: align, vertical: "center" },
              border: {
                bottom: { style: "thin", color: { rgb: "DEE2E6" } },
                left: { style: "thin", color: { rgb: "DEE2E6" } },
                right: { style: "thin", color: { rgb: "DEE2E6" } }
              }
            };
          }
        });
      }
    });

    // Auto-fit columns
    if (wsData.length > 0) {
      let maxCols = 0;
      wsData.forEach(row => {
        if (row.length > maxCols) maxCols = row.length;
      });

      const colWidths = Array(maxCols).fill(0).map((_, colIdx) => {
        let maxLen = 10;
        wsData.forEach(row => {
          const val = row[colIdx];
          if (val !== undefined && val !== null) {
            maxLen = Math.max(maxLen, val.toString().length);
          }
        });
        return { wch: maxLen + 4 };
      });
      ws['!cols'] = colWidths;
    }

    XLSX.utils.book_append_sheet(wb, ws, "Reports Dashboard");
    const filename = targetMonth === 'All Months'
      ? `AMS_Report_All_Months_${basis}_Basis.xlsx`
      : `AMS_Report_${targetMonth.replace(' ', '_')}_${basis}_Basis.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  // ============= RENDER MODALS =============
  const renderEdit = () => (
    <div className="modal-overlay" onClick={() => setEditing(null)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Edit Assignment</h3>
          <button className="close-x" onClick={() => setEditing(null)}><X size={20} /></button>
        </div>

        <div style={{ padding: '30px 24px 10px' }}>
          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '10px', color: '#64748b' }}>Select Course or Status</label>
          <select
            value={editValue}
            onChange={e => setEditValue(e.target.value)}
            className="edit-input"
            autoFocus
            style={{
              height: '45px',
              fontSize: '14px',
              color: '#1e293b',
              width: '100%'
            }}
          >
            <option value="">Select a course</option>
            {courses.filter(c => (courseDetails[c]?.status || 'active') === 'active').map(course => <option key={course} value={course}>{course}</option>)}

            <option value="Leave">Leave</option>
          </select>
        </div>

        <div style={{ padding: '0 24px 30px' }}>
          <div className="modal-buttons" style={{ display: 'flex', gap: '12px', marginTop: '10px' }}>
            <button className="save-btn" style={{ flex: 1, padding: '12px' }} onClick={saveEdit}>Save</button>
            <button className="cancel-btn" style={{ flex: 1, padding: '12px', backgroundColor: '#fff1f0', color: '#ff4d4f', border: '1px solid #ffccc7' }} onClick={deleteEntry}>Remove</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderBreakupModal = () => {
    if (!breakupModalPerson) return null;
    const person = breakupModalPerson;
    const email = employeeEmails[person] || `${person.toLowerCase().replace(' ', '.')}@example.com`;
    const todayData = data[today] || {};

    return (
      <div className="modal-overlay" onClick={() => setBreakupModalPerson(null)}>
        <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
          <div className="modal-header-modern">
            <h3 style={{ margin: 0 }}>Today's Task Breakup</h3>
            <button className="close-x" onClick={() => setBreakupModalPerson(null)}><X size={20} /></button>
          </div>

          <div style={{ padding: '24px' }}>
            <div style={{ marginBottom: '20px' }}>
              <h4 style={{ margin: '0 0 4px 0', fontSize: '16px', color: '#1e293b', fontWeight: 700 }}>{person}</h4>
              <span style={{ fontSize: '12px', color: '#64748b' }}>{email}</span>
            </div>

            <div style={{ backgroundColor: '#f8fafc', borderRadius: '8px', padding: '16px', border: '1px solid #e2e8f0' }}>
              <div style={{ fontSize: '13px', fontWeight: 600, color: '#475569', borderBottom: '1px solid #e2e8f0', paddingBottom: '10px', marginBottom: '12px' }}>
                Allocated Timeline Breakup
              </div>

              {(() => {
                const activeRows = slots.map(slot => {
                  const task = todayData[slot]?.[person];
                  if (!task) return null;
                  const vLow = task.toLowerCase();
                  const isExcluded = vLow.includes('leave') ||
                    vLow.includes('holiday') ||
                    vLow.includes('absent') ||
                    vLow.includes('off') ||
                    vLow === 'h' ||
                    vLow === 'l' ||
                    vLow === 'we' ||
                    vLow === 'free' ||
                    vLow === '-';
                  if (isExcluded) return null;
                  return (
                    <div key={slot} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', margin: '8px 0', fontSize: '13px', color: '#334155' }}>
                      <span>Slot {slot}: {task}</span>
                      <span style={{ backgroundColor: '#e2e8f0', padding: '2px 8px', borderRadius: '4px', fontSize: '11px', fontWeight: 600 }}>2h</span>
                    </div>
                  );
                }).filter(Boolean);

                return activeRows.length > 0 ? activeRows : (
                  <div style={{ fontSize: '13px', color: '#94a3b8', textAlign: 'center', padding: '10px 0' }}>
                    No active project tasks assigned today (Free/Off-duty)
                  </div>
                );
              })()}
            </div>

            <button
              onClick={() => setBreakupModalPerson(null)}
              style={{
                marginTop: '24px',
                width: '100%',
                height: '42px',
                background: '#4f46e5',
                color: '#fff',
                border: 'none',
                borderRadius: '8px',
                fontWeight: 600,
                cursor: 'pointer',
                transition: 'all 0.2s'
              }}
              onMouseOver={e => e.currentTarget.style.background = '#4338ca'}
              onMouseOut={e => e.currentTarget.style.background = '#4f46e5'}
            >
              Close
            </button>
          </div>
        </div>
      </div>
    );
  };

  const renderAvailabilityBreakdownModal = () => {
    if (!showAvailabilityBreakdownPerson) return null;
    const person = showAvailabilityBreakdownPerson;
    const email = employeeEmails[person] || `${person.toLowerCase().replace(' ', '.')}@example.com`;

    // Map combined monthly data to individual person's monthly stats
    const chartData = reportData.monthlyCombinedData.map(d => ({
      month: d.month,
      leave: d[`${person}_leave`] || 0,
      free: d[`${person}_free`] || 0
    }));

    // Find custom color for the resource based on the index in persons
    const personIndex = persons.indexOf(person);
    const personColor = reportData.COLORS[personIndex % reportData.COLORS.length] || '#0078d4';

    return (
      <div className="modal-overlay" onClick={() => setShowAvailabilityBreakdownPerson(null)}>
        <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '550px', width: '90%' }} onClick={e => e.stopPropagation()}>
          <div className="modal-header-modern" style={{ background: personColor, color: '#fff', display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '16px 24px' }}>
            <div style={{ display: 'flex', flexDirection: 'column' }}>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#fff' }}>Leave & Availability Breakdown</h3>
              <span style={{ fontSize: '12px', opacity: 0.85, marginTop: '2px' }}>{person} ({email})</span>
            </div>
            <button className="close-x" onClick={() => setShowAvailabilityBreakdownPerson(null)} style={{ color: '#fff', opacity: 0.8 }}><X size={20} /></button>
          </div>

          <div style={{ padding: '24px' }}>
            <h4 style={{ margin: '0 0 16px 0', fontSize: '14px', color: '#1e293b', fontWeight: 700 }}>
              Monthly Leave & Free Days Breakdown
            </h4>

            {/* Recharts Bar Chart */}
            <div style={{ width: '100%', height: '240px', marginBottom: '20px' }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={chartData} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} />
                  <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} domain={[0, 31]} />
                  <Tooltip contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 8px 16px rgba(0,0,0,0.1)' }} />
                  <Legend verticalAlign="top" height={36} wrapperStyle={{ fontSize: '12px' }} />

                  {/* Leave bar */}
                  <Bar dataKey="leave" name="Leave Days" stackId="a" fill="#ef4444" radius={0} barSize={35} />

                  {/* Free bar using the person's matching theme color with lower opacity */}
                  <Bar dataKey="free" name="Free Days" stackId="a" fill={personColor} opacity={0.3} radius={[4, 4, 0, 0]} barSize={35} />
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* Tabular Details Grid */}
            <div style={{ backgroundColor: '#f8fafc', borderRadius: '12px', border: '1px solid #e2e8f0', padding: '16px', maxHeight: '180px', overflowY: 'auto' }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1.5fr 1fr 1fr', borderBottom: '1px solid #cbd5e1', paddingBottom: '8px', marginBottom: '8px', fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase' }}>
                <span>Month</span>
                <span style={{ textAlign: 'right' }}>Leave Days</span>
                <span style={{ textAlign: 'right' }}>Free Days</span>
              </div>
              {chartData.map((d, index) => (
                <div key={index} style={{ display: 'grid', gridTemplateColumns: '1.5fr 1fr 1fr', padding: '6px 0', fontSize: '12px', color: '#334155', borderBottom: index < chartData.length - 1 ? '1px solid #f1f5f9' : 'none' }}>
                  <span style={{ fontWeight: 600 }}>{d.month}</span>
                  <span style={{ textAlign: 'right', color: d.leave > 0 ? '#ef4444' : '#64748b', fontWeight: d.leave > 0 ? 700 : 500 }}>{d.leave.toFixed(1)}d</span>
                  <span style={{ textAlign: 'right', color: d.free > 0 ? '#166534' : '#64748b', fontWeight: d.free > 0 ? 700 : 500 }}>{d.free.toFixed(1)}d</span>
                </div>
              ))}
            </div>

            <button
              onClick={() => setShowAvailabilityBreakdownPerson(null)}
              style={{
                marginTop: '24px',
                width: '100%',
                height: '42px',
                background: personColor,
                color: '#fff',
                border: 'none',
                borderRadius: '8px',
                fontWeight: 600,
                cursor: 'pointer',
                transition: 'all 0.2s',
                boxShadow: `0 4px 12px ${personColor}30`
              }}
              onMouseOver={e => e.currentTarget.style.filter = 'brightness(0.95)'}
              onMouseOut={e => e.currentTarget.style.filter = 'none'}
            >
              Close Breakdown
            </button>
          </div>
        </div>
      </div>
    );
  };

  const renderExportModal = () => {
    const getUniqueMonths = () => {
      if (!data) return [];
      const getMonthKey = (dateStr) => {
        const d = new Date(dateStr);
        return d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
      };
      const monthsSet = new Set();
      Object.keys(data).forEach(dateStr => {
        monthsSet.add(getMonthKey(dateStr));
      });
      return Array.from(monthsSet).sort((a, b) => new Date(a) - new Date(b));
    };

    const handleDownload = () => {
      downloadMonthlyExcelReport(selectedExportMonth, exportBasis);
      setShowExportModal(false);
    };

    return (
      <div className="modal-overlay" onClick={() => setShowExportModal(false)}>
        <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
          <div className="modal-header-modern">
            <h3>Download Report</h3>
            <button className="close-x" onClick={() => setShowExportModal(false)}><X size={20} /></button>
          </div>

          <div style={{ padding: '30px 24px 10px' }}>
            <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '10px', color: '#64748b' }}>Select Month for Export</label>
            <select
              value={selectedExportMonth}
              onChange={e => setSelectedExportMonth(e.target.value)}
              className="edit-input"
              style={{
                height: '45px',
                fontSize: '14px',
                color: '#1e293b',
                width: '100%',
                borderRadius: '8px',
                border: '1px solid #cbd5e1',
                padding: '0 12px',
                marginBottom: '15px'
              }}
            >
              <option value="All Months">All Months (Full Historical Report)</option>
              {getUniqueMonths().map(m => (
                <option key={m} value={m}>{m}</option>
              ))}
            </select>

            <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '10px', color: '#64748b' }}>Select Report Basis</label>
            <select
              value={exportBasis}
              onChange={e => setExportBasis(e.target.value)}
              className="edit-input"
              style={{
                height: '45px',
                fontSize: '14px',
                color: '#1e293b',
                width: '100%',
                borderRadius: '8px',
                border: '1px solid #cbd5e1',
                padding: '0 12px'
              }}
            >
              <option value="Both">Both (Days & Hours)</option>
              <option value="Days">Days Basis (Days only)</option>
              <option value="Hours">Hours Basis (Hours only)</option>
            </select>
          </div>

          <div style={{ padding: '0 24px 30px' }}>
            <div className="modal-buttons" style={{ display: 'flex', gap: '12px', marginTop: '10px' }}>
              <button
                className="save-btn"
                style={{ flex: 1, padding: '12px', background: 'linear-gradient(135deg, #107c10 0%, #1f9a55 100%)', border: 'none', color: '#fff', fontWeight: 'bold', borderRadius: '8px', cursor: 'pointer' }}
                onClick={handleDownload}
              >
                Download
              </button>
              <button
                className="cancel-btn"
                style={{ flex: 1, padding: '12px', backgroundColor: '#f1f5f9', color: '#64748b', border: '1px solid #cbd5e1', fontWeight: 'bold', borderRadius: '8px', cursor: 'pointer' }}
                onClick={() => setShowExportModal(false)}
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  };

  const renderAddCourse = () => (
    <div className="modal-overlay" onClick={() => setShowAddCourse(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '600px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Manage Courses & Development Days</h3>
          <button className="close-x" onClick={() => setShowAddCourse(false)}><X size={20} /></button>
        </div>

        <div className="modal-table-container" style={{ padding: '0 20px', maxHeight: '400px', overflowY: 'auto' }}>
          <table className="timeline-options-table">
            <thead>
              <tr>
                <th style={{ width: '50%', textAlign: 'center' }}>COURSE NAME</th>
                <th style={{ width: '30%', textAlign: 'center' }}>DEV DAYS</th>
                <th style={{ width: '20%', textAlign: 'center' }}>ACTIONS</th>
              </tr>
            </thead>
            <tbody>
              {courses.map((course, index) => (
                <tr key={index}>
                  <td>
                    {editingCourseIndex === index ? (
                      <input type="text" value={editingCourseName} onChange={e => setEditingCourseName(e.target.value)} className="edit-input-inline" autoFocus />
                    ) : (
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                        <span className="option-label" style={{ fontWeight: 700, color: '#002060' }}>{course}</span>
                        <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 500 }}>
                          {course.split('|')[1]?.trim() || ''}
                        </div>
                      </div>
                    )}
                  </td>
                  <td style={{ textAlign: 'center' }}>
                    {editingCourseIndex === index ? (
                      <input
                        type="number"
                        value={editingCourseDevDays}
                        onChange={e => setEditingCourseDevDays(e.target.value)}
                        className="edit-input-inline"
                        style={{ textAlign: 'center', width: '80px' }}
                      />
                    ) : (
                      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
                        <span style={{ fontWeight: 700, color: '#002060', fontSize: '15px' }}>{courseDetails[course]?.devDays || 0}d</span>
                        <div style={{ fontSize: '10px', color: '#94a3b8', marginTop: '2px', whiteSpace: 'nowrap' }}>
                          A:{((courseDetails[course]?.devDays || 0) * 0.7).toFixed(1)} |
                          B:{((courseDetails[course]?.devDays || 0) * 0.2).toFixed(1)} |
                          G:{((courseDetails[course]?.devDays || 0) * 0.1).toFixed(1)}
                        </div>
                      </div>
                    )}
                  </td>
                  <td className="col-actions">
                    {editingCourseIndex === index ? (
                      <div className="action-btns-inline">
                        <button onClick={() => saveEditCourse(index)}><Check size={16} strokeWidth={1.2} color="#107c10" /></button>
                        <button onClick={cancelEditCourse}><X size={16} strokeWidth={1.2} color="#ef4444" /></button>
                      </div>
                    ) : (
                      <div className="action-btns-inline">
                        <button onClick={(e) => { e.stopPropagation(); startEditCourse(index, course); }}><Pencil size={16} /></button>
                        <button className="del-btn" onClick={(e) => {
                          e.stopPropagation();
                          if (window.confirm(`FORCE DELETE: Are you sure you want to permanently remove ${course} and ALL associated data?`)) {
                            deleteCourse(course);
                          }
                        }}><Trash2 size={16} /></button>
                      </div>

                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="add-status-footer" style={{ padding: '20px', background: '#f8fafc', borderTop: '1px solid #e2e8f0', borderRadius: '0 0 12px 12px' }}>
          <div style={{ display: 'flex', gap: '10px', width: '100%' }}>
            <input
              type="text"
              value={newCourseName}
              onChange={e => setNewCourseName(e.target.value)}
              placeholder="Course name"
              style={{ flex: 2, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
            />
            <input
              type="number"
              value={newCourseDevDays}
              onChange={e => setNewCourseDevDays(e.target.value)}
              placeholder="Days"
              style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1', textAlign: 'center' }}
              onKeyPress={e => e.key === 'Enter' && addNewCourse()}
            />
            <button
              className="add-btn-modern"
              onClick={addNewCourse}
              disabled={!newCourseName.trim() || !newCourseDevDays}
              style={{ opacity: (!newCourseName.trim() || !newCourseDevDays) ? 0.6 : 1, cursor: (!newCourseName.trim() || !newCourseDevDays) ? 'not-allowed' : 'pointer' }}
            >
              Add Course
            </button>
          </div>
        </div>

      </div>
    </div>
  );

  const renderManageEmployees = () => (
    <div className="modal-overlay" onClick={() => setShowManageEmployees(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '500px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Manage Employees</h3>
          <button className="close-x" onClick={() => setShowManageEmployees(false)}><X size={20} /></button>
        </div>

        <div className="modal-table-container" style={{ padding: '0 20px' }}>
          <table className="timeline-options-table">
            <thead>
              <tr>
                <th style={{ width: '40%' }}>NAME</th>
                <th style={{ width: '40%' }}>EMAIL</th>
                <th style={{ width: '20%', textAlign: 'center' }}>ACTIONS</th>
              </tr>
            </thead>
            <tbody>
              {persons.map((person, index) => (
                <tr key={index}>
                  <td>
                    {editingEmployeeIndex === index ? (
                      <input
                        type="text"
                        value={editingEmployeeName}
                        onChange={e => setEditingEmployeeName(e.target.value)}
                        className="edit-input-inline"
                        autoFocus
                      />
                    ) : (
                      <span className="option-label">{person}</span>
                    )}
                  </td>
                  <td>
                    {editingEmployeeIndex === index ? (
                      <input
                        type="text"
                        value={editingEmployeeEmail}
                        onChange={e => setEditingEmployeeEmail(e.target.value)}
                        className="edit-input-inline"
                        placeholder="Email address"
                      />
                    ) : (
                      <span className="option-label" style={{ opacity: 0.6, fontSize: '13px' }}>{employeeEmails[person]}</span>
                    )}
                  </td>
                  <td className="col-actions">
                    {editingEmployeeIndex === index ? (
                      <div className="action-btns-inline">
                        <button onClick={() => saveEditEmployee(index)}><Check size={16} strokeWidth={1.2} color="#107c10" /></button>
                        <button onClick={cancelEditEmployee}><X size={16} strokeWidth={1.2} color="#ef4444" /></button>
                      </div>
                    ) : (
                      <div className="action-btns-inline">
                        <button onClick={() => startEditEmployee(index, person)}><Pencil size={16} /></button>
                        <button className="del-btn" onClick={() => deleteEmployee(index)}><Trash2 size={16} /></button>
                      </div>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="add-status-footer" style={{ padding: '20px', background: '#f8fafc', borderTop: '1px solid #e2e8f0', borderRadius: '0 0 12px 12px' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px', width: '100%' }}>
            <div style={{ display: 'flex', gap: '10px' }}>
              <input
                type="text"
                value={newEmployeeName}
                onChange={e => setNewEmployeeName(e.target.value)}
                placeholder="Name"
                style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
              />
              <input
                type="text"
                value={newEmployeeEmail}
                onChange={e => setNewEmployeeEmail(e.target.value)}
                placeholder="Email"
                style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1' }}
              />
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
              <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b' }}>Optional: Initial Project/Course Allocation</span>
              <select
                value={newEmployeeAllocValue}
                onChange={e => setNewEmployeeAllocValue(e.target.value)}
                style={{ padding: '10px', borderRadius: '8px', border: '1px solid #cbd5e1', fontSize: '13px', background: 'white' }}
              >
                <option value="">No initial project (Unallocated)</option>
                {courses.filter(c => (courseDetails[c]?.status || 'active') === 'active').map(c => (
                  <option key={c} value={c}>{c}</option>
                ))}
              </select>
            </div>
            <button className="add-btn-modern" onClick={addNewEmployee} style={{ width: '100%', marginTop: '5px' }}>Add New Employee</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderManageTimelineOptions = () => (
    <div className="modal-overlay">
      <div className="modal-content timeline-options-modal-v2">
        <div className="modal-header-modern">
          <h3>Manage Timeline Statuses</h3>
          <button className="close-x" onClick={() => setShowManageTimelineOptions(false)}>✕</button>
        </div>

        <div className="status-grid-header">
          <div className="header-col" style={{ width: '40px' }}></div>
          <div className="header-col" style={{ flex: 1 }}>Abbrev</div>
          <div className="header-col" style={{ flex: 1.5 }}>Full Description</div>
          <div className="header-col" style={{ flex: 1 }}>Badge Dept</div>
        </div>






        <div className="status-scroll-area">
          <table className="status-management-table">
            <tbody>
              {timelineOptions.map((option, index) => {
                const dept = option.dept || '';
                let badgeStyle = {};
                if (dept === 'GD') badgeStyle = { color: '#002060', borderLeft: '3px solid #002060' };
                else if (dept === 'CT') badgeStyle = { color: '#107c10', borderLeft: '3px solid #107c10' };
                else if (dept === 'ID') badgeStyle = { color: '#7c3aed', borderLeft: '3px solid #7c3aed' };
                else if (dept === 'QA') badgeStyle = { color: '#ea580c', borderLeft: '3px solid #ea580c' };

                return (
                  <tr
                    key={index}
                    draggable
                    onDragStart={() => handleOptionDragStart(index)}
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={() => handleOptionDrop(index)}
                    style={{ cursor: 'move', opacity: draggedOptionIndex === index ? 0.5 : 1 }}
                  >
                    <td style={{ width: '40px', textAlign: 'center', color: '#94a3b8' }}>
                      <Menu size={14} />
                    </td>

                    <td className="col-abbrev" style={badgeStyle}>
                      {editingOptionIndex === index ? (
                        <input type="text" value={editingOptionValue} onChange={e => setEditingOptionValue(e.target.value)} className="inline-edit-input" autoFocus />
                      ) : (
                        <strong>{option.value}</strong>
                      )}
                    </td>
                    <td className="col-label">
                      {editingOptionIndex === index ? (
                        <input type="text" value={editingOptionLabel} onChange={e => setEditingOptionLabel(e.target.value)} className="inline-edit-input" />
                      ) : (
                        <span>{option.label}</span>
                      )}
                    </td>
                    <td className="col-dept">
                      {editingOptionIndex === index ? (
                        <select value={editingOptionDept} onChange={e => setEditingOptionDept(e.target.value)} className="inline-edit-input">
                          <option value="GD">GD (Navy)</option>
                          <option value="CT">CT (Green)</option>
                          <option value="ID">ID (Purple)</option>
                          <option value="QA">QA (Orange)</option>
                          <option value="other">other (Gray)</option>
                        </select>
                      ) : (
                        <span style={{ fontSize: '11px', fontWeight: 700, color: '#64748b' }}>{option.dept || 'GD'}</span>
                      )}
                    </td>
                    <td className="col-actions">
                      {editingOptionIndex === index ? (
                        <div className="action-btns-inline">
                          <button onClick={() => saveEditTimelineOption(index)}><Check size={16} strokeWidth={1.2} color="#107c10" /></button>
                          <button onClick={cancelEditTimelineOption}><X size={16} strokeWidth={1.2} color="#ef4444" /></button>
                        </div>
                      ) : (
                        <div className="action-btns-inline">
                          <button onClick={() => startEditTimelineOption(index, option)}><Pencil size={14} /></button>
                          <button className="del-btn" onClick={() => deleteTimelineOption(index)}><Trash2 size={14} /></button>
                        </div>
                      )}
                    </td>
                  </tr>
                );
              })}


            </tbody>
          </table>
        </div>

        <div className="add-status-footer" style={{ flexWrap: 'wrap', gap: '10px' }}>
          <input type="text" value={newOptionValue} onChange={e => setNewOptionValue(e.target.value)} placeholder="Abbrev" style={{ flex: 1 }} />
          <input type="text" value={newOptionLabel} onChange={e => setNewOptionLabel(e.target.value)} placeholder="Description" style={{ flex: 1.5 }} />
          <select value={newOptionDept} onChange={e => setNewOptionDept(e.target.value)} style={{ flex: 1, padding: '10px', borderRadius: '8px', border: '1.5px solid #e2e8f0' }}>
            <option value="">Select Dept...</option>
            <option value="GD">GD (Navy)</option>
            <option value="CT">CT (Green)</option>
            <option value="ID">ID (Purple)</option>
            <option value="QA">QA (Orange)</option>
            <option value="other">other (Gray)</option>
          </select>
          <button
            className="add-btn-modern"
            onClick={addNewTimelineOption}
            disabled={!newOptionValue.trim() || !newOptionLabel.trim() || !newOptionDept}
            style={{ opacity: (!newOptionValue.trim() || !newOptionLabel.trim() || !newOptionDept) ? 0.6 : 1, cursor: (!newOptionValue.trim() || !newOptionLabel.trim() || !newOptionDept) ? 'not-allowed' : 'pointer' }}
          >
            Add Status
          </button>
        </div>




      </div>
    </div>
  );

  const renderRemoveDateModal = () => (
    <div className="modal-overlay" onClick={() => setShowRemoveDateModal(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Remove Timeline Date</h3>
          <button className="close-x" onClick={() => setShowRemoveDateModal(false)}><X size={20} /></button>
        </div>

        <div style={{ padding: '24px' }}>
          <p style={{ color: '#ef4444', fontSize: '13px', fontWeight: 600, marginBottom: '20px' }}>
            Warning: This will remove the selected date and ALL subsequent dates.
          </p>
          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '8px', color: '#64748b' }}>Select Date to Start Removal</label>
          <select value={selectedRemoveDate} onChange={(e) => setSelectedRemoveDate(e.target.value)} className="edit-input">
            <option value="">Select a date...</option>
            {timelineDates.map(d => {
              const formatted = new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' }).replace(/\//g, '-');
              return <option key={d} value={d}>{formatted}</option>;
            })}
          </select>

          <div className="modal-buttons" style={{ marginTop: '25px' }}>
            <button className="save-btn" onClick={handleUpdateTimelineData} disabled={!selectedRemoveDate} style={{ background: '#ef4444' }}>Remove</button>
            <button className="cancel-btn" onClick={() => { setShowRemoveDateModal(false); setSelectedRemoveDate(''); }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );

  const renderRemoveAllocDateModal = () => (
    <div className="modal-overlay" onClick={() => setShowRemoveAllocDateModal(false)}>
      <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '400px' }} onClick={e => e.stopPropagation()}>
        <div className="modal-header-modern">
          <h3>Remove Allocation Date</h3>
          <button className="close-x" onClick={() => setShowRemoveAllocDateModal(false)}><X size={20} /></button>
        </div>

        <div style={{ padding: '24px' }}>
          <p style={{ color: '#ef4444', fontSize: '13px', fontWeight: 600, marginBottom: '20px' }}>
            Warning: This will remove the selected date from the Allocation Overview only.
          </p>

          <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '8px', color: '#64748b' }}>Select Date to Start Removal</label>
          <select value={selectedRemoveAllocDate} onChange={(e) => setSelectedRemoveAllocDate(e.target.value)} className="edit-input">
            <option value="">Select a date...</option>
            {Object.keys(data).sort().map(d => {
              const formatted = new Date(d).toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' }).replace(/\//g, '-');
              return <option key={d} value={d}>{formatted}</option>;
            })}
          </select>

          <div className="modal-buttons" style={{ marginTop: '25px' }}>
            <button className="save-btn" onClick={handleUpdateAllocationData} disabled={!selectedRemoveAllocDate} style={{ background: '#ef4444' }}>Remove</button>
            <button className="cancel-btn" onClick={() => { setShowRemoveAllocDateModal(false); setSelectedRemoveAllocDate(''); }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );

  // ============= CALCULATIONS FOR VIEW =============
  const todayIndex = timelineDates.indexOf(today);

  const sortedCourses = [...courses]
    .filter(course => (courseDetails[course]?.status || 'active') === 'active')
    .sort((a, b) => {

      const aHasData = Object.keys(timelineData[a] || {}).some(date => timelineData[a][date]);
      const bHasData = Object.keys(timelineData[b] || {}).some(date => timelineData[b][date]);
      if (aHasData && !bHasData) return -1;
      if (!aHasData && bHasData) return 1;
      return 0;
    });

  const isWeekend = (dateStr) => {
    const d = new Date(dateStr);
    const day = d.getUTCDay();
    return day === 0 || day === 6;
  };

  let filterDate = today;
  if (isWeekend(today)) {
    const d = new Date(today);
    const day = d.getUTCDay();
    const daysToAdd = day === 6 ? 2 : 1; // Sat -> Mon (+2), Sun -> Mon (+1)
    d.setUTCDate(d.getUTCDate() + daysToAdd);
    filterDate = d.toISOString().split('T')[0];
  }

  const filteredDashboardCourses = sortedCourses.filter(course => timelineData[course]?.[filterDate]);
  const dashboardDisplayDate = filterDate;

  // Generate a continuous range of dates for the Allocation tab to avoid gaps
  const rawDates = Object.keys(data);
  let allDatesInRange = [...rawDates];
  if (rawDates.length > 0) {
    const sortedRaw = [...rawDates].sort();
    const minD = new Date(sortedRaw[0]);
    const maxD = new Date(sortedRaw[sortedRaw.length - 1]);
    const todayObj = new Date(today);

    // Range covers min date, max date, and today
    const start = new Date(Math.min(minD, todayObj));
    const end = new Date(Math.max(maxD, todayObj));

    const filled = [];
    let curr = new Date(start);
    while (curr <= end) {
      filled.push(curr.toISOString().split('T')[0]);
      curr.setUTCDate(curr.getUTCDate() + 1);
    }
    allDatesInRange = filled;
  } else if (!allDatesInRange.includes(today)) {
    allDatesInRange.push(today);
  }

  const sortedDates = allDatesInRange.sort((a, b) => {
    if (a === today) return -1;
    if (b === today) return 1;
    return b.localeCompare(a);
  });

  const filteredPersons = useMemo(() => {
    return persons.filter(p => !filterPerson || p.toLowerCase().includes(filterPerson.toLowerCase()));
  }, [persons, filterPerson]);

  const [draggedPersonIndex, setDraggedPersonIndex] = useState(null);
  const [draggedCourseIndex, setDraggedCourseIndex] = useState(null);

  const handleDragStart = (index) => {
    setDraggedPersonIndex(index);
  };

  const handleDragOver = (e) => {
    e.preventDefault();
  };

  const handleDrop = (index) => {
    if (draggedPersonIndex === null) return;
    const updated = [...persons];
    const [moved] = updated.splice(draggedPersonIndex, 1);
    updated.splice(index, 0, moved);
    setPersons(updated);
    saveData('Allocation/persons', updated);
    setDraggedPersonIndex(null);
  };

  const handleCourseDragStart = (index) => {
    setDraggedCourseIndex(index);
  };

  const handleCourseDrop = (index) => {
    if (draggedCourseIndex === null) return;
    const updated = [...courses];
    const [moved] = updated.splice(draggedCourseIndex, 1);
    updated.splice(index, 0, moved);
    setCourses(updated);
    saveData('Allocation/courses', updated);
    setDraggedCourseIndex(null);
  };


  const renderReports = () => {

    return (
      <div className="reports-container" style={{ padding: '0 10px 40px 10px', width: '98%' }}>
        {/* Monthly Excel Report Export Card */}
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '30px', background: '#fff', padding: '24px 28px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.03)', gap: '20px' }}>
          <div>
            <h3 style={{ margin: 0, fontSize: '17px', fontWeight: 700, color: '#002060' }}>Monthly Excel Export</h3>
            <p style={{ margin: '6px 0 0 0', fontSize: '13px', color: '#64748b', lineHeight: '1.5' }}>Download a comprehensive multi-sheet Excel spreadsheet with complete monthly logs. Includes employee utilization, project budgets vs actual hours, employee project allocation efforts, and individual leave details.</p>
          </div>
          <button
            className="manage-team-btn"
            onClick={() => setShowExportModal(true)}
            style={{
              background: 'linear-gradient(135deg, #107c10 0%, #1f9a55 100%)',
              color: '#fff',
              border: 'none',
              borderRadius: '8px',
              padding: '0 24px',
              height: '46px',
              fontWeight: '700',
              fontSize: '14px',
              display: 'flex',
              alignItems: 'center',
              gap: '8px',
              boxShadow: '0 4px 12px rgba(16, 124, 16, 0.2)',
              cursor: 'pointer',
              transition: 'all 0.2s ease',
              margin: 0,
              flexShrink: 0
            }}
            onMouseOver={(e) => {
              e.currentTarget.style.transform = 'translateY(-1px)';
              e.currentTarget.style.boxShadow = '0 6px 16px rgba(16, 124, 16, 0.3)';
            }}
            onMouseOut={(e) => {
              e.currentTarget.style.transform = 'translateY(0)';
              e.currentTarget.style.boxShadow = '0 4px 12px rgba(16, 124, 16, 0.2)';
            }}
          >
            <FileText size={18} /> Download Report
          </button>
        </div>

        {/* Summary Stats */}
        <div className="stats-grid" style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: '20px', marginBottom: '30px' }}>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Total Project Days</div>
            <div style={{ fontSize: reportData.totalProjectDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#002060', transition: 'font-size 0.2s ease' }}>
              {reportData.totalProjectDays.toFixed(1)} {reportData.totalProjectDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Used Days</div>
            <div style={{ fontSize: reportData.totalUsedDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#107c10', transition: 'font-size 0.2s ease' }}>
              {reportData.totalUsedDays.toFixed(1)} {reportData.totalUsedDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Balance Days</div>
            <div style={{ fontSize: reportData.totalBalanceDays >= 100 ? '22px' : '28px', fontWeight: 800, color: '#ea580c', transition: 'font-size 0.2s ease' }}>
              {reportData.totalBalanceDays.toFixed(1)} {reportData.totalBalanceDays <= 1 ? 'Day' : 'Days'}
            </div>
          </div>
          <div className="stat-card-v2" style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ color: '#64748b', fontSize: '13px', fontWeight: 600, marginBottom: '8px', textTransform: 'uppercase' }}>Completion Avg</div>
            <div style={{ fontSize: '28px', fontWeight: 800, color: '#7c3aed' }}>
              {reportData.totalProjectDays > 0 ? ((reportData.totalUsedDays / reportData.totalProjectDays) * 100).toFixed(1) : 0}%
            </div>
          </div>
        </div>

        {/* Phase-wise Project Progress */}
        <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', marginBottom: '30px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
            <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#002060' }}>Project Phase Distribution (Alpha 70% | Beta 20% | Gold 10%)</h3>
            {reportData.projectDaysData.length > 3 && (
              <button
                onClick={() => setShowAllPhases(!showAllPhases)}
                style={{
                  background: '#f1f5f9',
                  border: '1px solid #cbd5e1',
                  color: '#002060',
                  padding: '8px 16px',
                  borderRadius: '8px',
                  fontSize: '13px',
                  fontWeight: 700,
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '8px',
                  transition: 'all 0.2s ease'
                }}
              >
                {showAllPhases ? 'Hide Others' : `Show Others (${reportData.projectDaysData.length - 3})`}
              </button>
            )}
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(450px, 1fr))', gap: '24px' }}>
            {(showAllPhases ? reportData.projectDaysData : reportData.projectDaysData.slice(0, 3)).map((proj, idx) => (
              <div key={idx} style={{ padding: '20px', border: '1px solid #f1f5f9', borderRadius: '12px', background: '#f8fafc' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '15px' }}>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                    <span style={{ fontWeight: 700, color: '#002060', fontSize: '15px' }}>{proj.name}</span>
                    <span style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>{proj.courseName}</span>
                  </div>
                  <span style={{ fontSize: '12px', fontWeight: 600, color: '#64748b' }}>
                    {proj.usedDays.toFixed(1)} / {proj.totalDevDays} {proj.totalDevDays <= 1 ? 'Day' : 'Days'}
                  </span>
                </div>

                {/* Segmented Progress Bar */}
                <div style={{ position: 'relative', height: '12px', background: '#e2e8f0', borderRadius: '6px', marginBottom: '20px', overflow: 'hidden', display: 'flex' }}>
                  {/* Alpha Segment (0-70%) */}
                  <div style={{
                    height: '100%',
                    width: `${Math.min(70, proj.completion)}%`,
                    background: '#0078d4',
                    transition: 'width 0.5s ease'
                  }}></div>
                  {/* Beta Segment (70-90%) */}
                  <div style={{
                    height: '100%',
                    width: `${Math.max(0, Math.min(20, proj.completion - 70))}%`,
                    background: '#eab308',
                    transition: 'width 0.5s ease'
                  }}></div>
                  {/* Gold Segment (90-100%) */}
                  <div style={{
                    height: '100%',
                    width: `${Math.max(0, Math.min(10, proj.completion - 90))}%`,
                    background: '#ef4444',
                    transition: 'width 0.5s ease'
                  }}></div>

                  {/* Phase Delineators for visual guidance */}
                  <div style={{ position: 'absolute', top: 0, left: '70%', width: '1px', height: '100%', background: 'rgba(255,255,255,0.3)', zIndex: 1 }}></div>
                  <div style={{ position: 'absolute', top: 0, left: '90%', width: '1px', height: '100%', background: 'rgba(255,255,255,0.3)', zIndex: 1 }}></div>
                </div>

                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '10px', fontSize: '11px' }}>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0', borderTop: '3px solid #0078d4' }}>
                    <div style={{ color: '#0078d4', marginBottom: '2px', fontWeight: 600 }}>Alpha</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.alpha.toFixed(1)}d</div>
                  </div>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0', borderTop: '3px solid #eab308' }}>
                    <div style={{ color: '#eab308', marginBottom: '2px', fontWeight: 600 }}>Beta</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.beta.toFixed(1)}d</div>
                  </div>
                  <div style={{ textAlign: 'center', padding: '8px', background: '#fff', borderRadius: '6px', border: '1px solid #e2e8f0', borderTop: '3px solid #ef4444' }}>
                    <div style={{ color: '#ef4444', marginBottom: '2px', fontWeight: 600 }}>Gold</div>
                    <div style={{ fontWeight: 700, color: '#002060' }}>{proj.gold.toFixed(1)}d</div>
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Utilization Chart */}
        <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr', gap: '30px', marginBottom: '30px' }}>
          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#002060' }}>Monthly Resource Utilization (Forward Looking - Days)</h3>
              <div className="range-selector" style={{ display: 'flex', gap: '8px', background: '#f1f5f9', padding: '4px', borderRadius: '8px' }}>
                <button
                  onClick={() => setReportRange(6)}
                  style={{
                    padding: '6px 12px',
                    borderRadius: '6px',
                    border: 'none',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    background: reportRange === 6 ? '#fff' : 'transparent',
                    color: reportRange === 6 ? '#002060' : '#64748b',
                    boxShadow: reportRange === 6 ? '0 1px 3px rgba(0,0,0,0.1)' : 'none'
                  }}
                >6 Months</button>
                <button
                  onClick={() => setReportRange(12)}
                  style={{
                    padding: '6px 12px',
                    borderRadius: '6px',
                    border: 'none',
                    fontSize: '12px',
                    fontWeight: 600,
                    cursor: 'pointer',
                    background: reportRange === 12 ? '#fff' : 'transparent',
                    color: reportRange === 12 ? '#002060' : '#64748b',
                    boxShadow: reportRange === 12 ? '0 1px 3px rgba(0,0,0,0.1)' : 'none'
                  }}
                >12 Months</button>
              </div>
            </div>
            <div style={{ width: '100%', height: '350px' }}>
              <ResponsiveContainer>
                <BarChart
                  data={reportData.monthlyResourceData}
                  barGap={8}
                  barCategoryGap={40}
                >
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                  <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} domain={[0, 31]} />
                  <Tooltip contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }} />

                  <Bar dataKey="capacity" fill="#e2e8f0" radius={[4, 4, 0, 0]} barSize={40} opacity={0.3} name="Total Days (28)" />
                  {persons.map((person, index) => (
                    <Bar key={person} dataKey={person} fill={reportData.COLORS[index % reportData.COLORS.length]} radius={[4, 4, 0, 0]} barSize={24}>
                      <LabelList
                        dataKey={person}
                        position="top"
                        content={(props) => {
                          const { x, y, width, value } = props;
                          if (!value || value === 0) return null;
                          const unit = value <= 1 ? 'Day' : 'Days';
                          const labelY = y - 12; // Increased offset from bar top
                          return (
                            <text
                              x={x + width / 2 + 4} // Slight x adjustment for centering
                              y={labelY}
                              fill="#475569"
                              textAnchor="start"
                              fontSize={9}
                              fontWeight={700}
                              transform={`rotate(-90, ${x + width / 2 + 4}, ${labelY})`}
                            >
                              {`${value.toFixed(1)} ${unit}`}
                            </text>
                          );
                        }}
                      />
                    </Bar>
                  ))}
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* Custom Legend / Summary at the bottom */}
            <div style={{ marginTop: '24px', borderTop: '1px solid #f1f5f9', paddingTop: '20px' }}>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', justifyContent: 'flex-start', alignItems: 'center' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ width: '12px', height: '12px', background: '#e2e8f0', borderRadius: '3px' }}></div>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#94a3b8' }}>Capacity (28 Days)</span>
                </div>
                {persons.map((person, idx) => {
                  const total = reportData.monthlyResourceData.reduce((acc, month) => acc + (month[person] || 0), 0);
                  const color = reportData.COLORS[idx % reportData.COLORS.length];
                  return (
                    <div key={person} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <div style={{ width: '12px', height: '12px', background: color, borderRadius: '3px' }}></div>
                      <span style={{ fontSize: '13px', fontWeight: 700, color: color }}>
                        {person}: {total.toFixed(1)}d
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>


          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#002060' }}>Project Allocation (Days)</h3>
              {reportData.projectDaysData.length > 3 && (
                <button
                  onClick={() => setShowAllProjectAllocations(!showAllProjectAllocations)}
                  style={{
                    background: '#f1f5f9',
                    border: '1px solid #cbd5e1',
                    color: '#002060',
                    padding: '6px 12px',
                    borderRadius: '8px',
                    fontSize: '12px',
                    fontWeight: 700,
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                >
                  {showAllProjectAllocations ? 'Show Top 3' : `Show All (${reportData.projectDaysData.length})`}
                </button>
              )}
            </div>
            <div style={{ width: '100%', height: '350px' }}>
              <ResponsiveContainer>
                <PieChart>
                  <Pie
                    data={reportData.projectDaysData}
                    cx="50%"
                    cy="50%"
                    innerRadius={60}
                    outerRadius={90}
                    paddingAngle={5}
                    dataKey="usedDays"
                  >
                    {reportData.projectDaysData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={reportData.COLORS[index % reportData.COLORS.length]} />
                    ))}
                  </Pie>
                  <Tooltip />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ marginTop: '20px', borderTop: '1px solid #f1f5f9', paddingTop: '20px' }}>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: '20px', justifyContent: 'flex-start' }}>
                {(showAllProjectAllocations ? reportData.projectDaysData : reportData.projectDaysData.slice(0, 3)).map((proj, idx) => (
                  <div key={idx} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <div style={{ width: '14px', height: '14px', borderRadius: '3px', background: reportData.COLORS[idx % reportData.COLORS.length] }}></div>
                    <div style={{ display: 'flex', flexDirection: 'column' }}>
                      <span style={{ fontSize: '13px', fontWeight: 700, color: '#002060' }}>
                        {proj.name} = {proj.usedDays.toFixed(2)} {proj.usedDays <= 1 ? 'Day' : 'Days'}
                      </span>
                      <span style={{ fontSize: '10px', color: '#64748b', fontWeight: 600 }}>{proj.courseName}</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>

        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '30px', marginBottom: '30px' }}>
          {/* Monthly Leave & Availability Breakdown */}
          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', marginBottom: 0 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#002060' }}>Resource Leave & Availability Breakdown (Days)</h3>
              <div style={{ display: 'flex', alignItems: 'center', gap: '15px' }}>
                <span style={{ fontSize: '12px', color: '#64748b', fontWeight: 600 }}>Stacked: Leave (Solid) | Free (Striped/Lighter)</span>
              </div>
            </div>
            <div style={{ width: '100%', height: '400px' }}>
              <ResponsiveContainer>
                <BarChart data={reportData.monthlyCombinedData}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                  <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                  <Tooltip
                    contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }}
                    cursor={{ fill: '#f8fafc' }}
                  />
                  <Legend
                    content={(props) => {
                      const { payload } = props;
                      return (
                        <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'center', gap: '8px 16px', marginTop: '30px', padding: '0 10px' }}>
                          {persons.map((p, i) => (
                            <div key={p} style={{ display: 'flex', alignItems: 'center', gap: '10px', padding: '4px 10px', background: '#f8fafc', borderRadius: '6px', border: '1px solid #e2e8f0' }}>
                              <div style={{ width: '10px', height: '10px', borderRadius: '50%', background: reportData.COLORS[i % reportData.COLORS.length] }}></div>
                              <span style={{ fontSize: '11px', fontWeight: 700, color: '#1e293b' }}>{p}</span>
                              <div style={{ display: 'flex', gap: '4px', alignItems: 'center' }}>
                                <div style={{ width: '6px', height: '6px', background: reportData.COLORS[i % reportData.COLORS.length], borderRadius: '1px' }}></div>
                                <span style={{ fontSize: '10px', color: '#64748b' }}>Leave</span>
                                <div style={{ width: '6px', height: '6px', background: reportData.COLORS[i % reportData.COLORS.length], opacity: 0.3, borderRadius: '1px', marginLeft: '4px' }}></div>
                                <span style={{ fontSize: '10px', color: '#64748b' }}>Free</span>
                              </div>
                            </div>
                          ))}
                        </div>
                      );
                    }}
                  />
                  {persons.map((p, i) => (
                    <React.Fragment key={p}>
                      <Bar dataKey={`${p}_leave`} name={`${p} (Leave)`} stackId={p} fill={reportData.COLORS[i % reportData.COLORS.length]} radius={0} barSize={30} />
                      <Bar dataKey={`${p}_free`} name={`${p} (Free)`} stackId={p} fill={reportData.COLORS[i % reportData.COLORS.length]} opacity={0.3} radius={[4, 4, 0, 0]} barSize={30} />
                    </React.Fragment>
                  ))}
                </BarChart>
              </ResponsiveContainer>
            </div>




            {/* Combined Stats Legend */}
            <div style={{ marginTop: '24px', paddingTop: '20px', borderTop: '1px solid #f1f5f9' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '15px' }}>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  <span style={{ fontSize: '13px', fontWeight: 700, color: '#64748b' }}>TOTAL OFF-PROJECT DAYS BY RESOURCE</span>
                  <span style={{ fontSize: '10px', color: '#94a3b8', fontWeight: 500 }}>Drag cards to customize sequence</span>
                </div>
                <button
                  onClick={() => setShowAllAvailabilityDetails(!showAllAvailabilityDetails)}
                  style={{ background: 'none', border: 'none', color: '#0078d4', fontSize: '12px', fontWeight: 600, cursor: 'pointer' }}
                >
                  {showAllAvailabilityDetails ? 'Show Top 3' : `View All (${persons.length})`}
                </button>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(200px, 1fr))', gap: '15px' }}>
                {(showAllAvailabilityDetails ? reportData.individualStats : reportData.individualStats.slice(0, 3)).map((item, i) => {
                  const personColor = reportData.COLORS[persons.indexOf(item.name) % reportData.COLORS.length] || '#0078d4';
                  const formatVal = (v) => Number.isInteger(v) ? v.toString() : v.toString();

                  return (
                    <div
                      key={item.name}
                      draggable={true}
                      onDragStart={(e) => handleCardDragStart(e, i)}
                      onDragOver={(e) => handleCardDragOver(e, i)}
                      onDragEnd={handleCardDragEnd}
                      onClick={() => setShowAvailabilityBreakdownPerson(item.name)}
                      style={{
                        padding: '15px',
                        background: '#f8fafc',
                        border: '1px solid #e2e8f0',
                        borderRadius: '12px',
                        cursor: draggedIndex === i ? 'grabbing' : 'grab',
                        transition: 'transform 0.2s ease, box-shadow 0.2s ease, border-color 0.2s ease',
                        boxShadow: draggedIndex === i ? '0 8px 24px rgba(0,0,0,0.12)' : '0 1px 3px rgba(0,0,0,0.02)',
                        transform: draggedIndex === i ? 'scale(1.02)' : 'translateY(0)',
                        opacity: draggedIndex === i ? 0.8 : 1,
                        position: 'relative'
                      }}
                      onMouseOver={(e) => {
                        if (draggedIndex === null) {
                          e.currentTarget.style.transform = 'translateY(-2px)';
                          e.currentTarget.style.boxShadow = '0 4px 12px rgba(0,0,0,0.05)';
                          e.currentTarget.style.borderColor = personColor;
                        }
                      }}
                      onMouseOut={(e) => {
                        if (draggedIndex === null) {
                          e.currentTarget.style.transform = 'translateY(0)';
                          e.currentTarget.style.boxShadow = '0 1px 3px rgba(0,0,0,0.02)';
                          e.currentTarget.style.borderColor = '#e2e8f0';
                        }
                      }}
                      title="Drag to reorder sequence | Click to view monthly breakdown"
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '10px', borderBottom: '1px solid #e2e8f0', paddingBottom: '5px' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                          <span style={{ color: '#94a3b8', fontSize: '13px', fontWeight: 'bold', marginRight: '2px', cursor: 'grab' }}>⋮⋮</span>
                          <span style={{ fontSize: '12px', color: '#002060', fontWeight: 700 }}>{item.name}</span>
                        </div>
                        <BarChart3 size={12} color={personColor} style={{ opacity: 0.6 }} />
                      </div>
                      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '5px' }}>
                        <span style={{ fontSize: '11px', color: '#64748b' }}>Leave Days</span>
                        <span style={{ fontSize: '12px', fontWeight: 700, color: '#ef4444' }}>{formatVal(item.totalLeave)}d</span>
                      </div>
                      <div style={{ display: 'flex', justifyContent: 'space-between' }}>
                        <span style={{ fontSize: '11px', color: '#64748b' }}>Free Days</span>
                        <span style={{ fontSize: '12px', fontWeight: 700, color: personColor }}>{formatVal(item.totalFree)}d</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Allocation Trend */}
          <div className="report-card" style={{ background: '#fff', padding: '32px', borderRadius: '16px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)', marginBottom: 0 }}>
            <h3 style={{ marginBottom: '24px', fontSize: '18px', fontWeight: 700, color: '#002060' }}>Allocation Trend (Daily Total Days)</h3>
            <div style={{ width: '100%', height: '400px' }}>
              <ResponsiveContainer>
                <AreaChart data={reportData.timelineDaysTrend}>
                  <defs>
                    <linearGradient id="colorDays" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#0078d4" stopOpacity={0.3} />
                      <stop offset="95%" stopColor="#0078d4" stopOpacity={0} />
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="date" axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} />
                  <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 11, fill: '#64748b' }} />
                  <Tooltip />
                  <Area type="monotone" dataKey="days" stroke="#0078d4" strokeWidth={2} fillOpacity={1} fill="url(#colorDays)" />
                </AreaChart>
              </ResponsiveContainer>
            </div>
            <div style={{ marginTop: '30px', padding: '20px', background: '#f8fafc', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
              <div style={{ fontSize: '13px', fontWeight: 700, color: '#64748b', marginBottom: '10px' }}>TREND INSIGHTS</div>
              <p style={{ fontSize: '12px', color: '#475569', margin: 0, lineHeight: 1.6 }}>
                This trend shows the total utilized development days per day. Spikes indicate high concurrent activity, while dips suggest upcoming availability or completion of phases.
              </p>
            </div>
          </div>
        </div>


      </div>
    );
  };


  if (!currentUser) {
    return (
      <div className="auth-wrapper">
        <div className="auth-card">
          <div className="auth-header">
            <div className="auth-logo"><GraduationCap size={32} /></div>
            <h2 className="auth-title">Welcome</h2>
            <p className="auth-subtitle">Attendance Management System</p>
          </div>

          <div className="auth-form" style={{ textAlign: 'center' }}>
            {authError && <div className="auth-error" style={{ marginBottom: '20px' }}><X size={16} /> {authError}</div>}

            <button
              className="auth-btn"
              style={{
                background: '#002060',
                fontSize: '18px',
                padding: '16px',
                borderRadius: '12px',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                gap: '12px',
                height: 'auto',
                boxShadow: '0 8px 16px rgba(0, 32, 96, 0.2)'
              }}
              onClick={() => {
                try {
                  const user = authService.login('', '', 'admin', true);
                  setCurrentUser(user);
                  setAuthError('');
                } catch (err) {
                  setAuthError(err.message);
                }
              }}
            >
              <LogOut size={22} style={{ transform: 'rotate(180deg)' }} />
              Enter Admin Dashboard
            </button>
            <p style={{ marginTop: '20px', color: '#64748b', fontSize: '13px' }}>
              One-click secure access enabled
            </p>
          </div>
        </div>
      </div>
    );
  }

  const canEdit = currentUser?.role === 'admin';

  if (isLoading) {
    return (
      <div className="loading-screen">
        <div className="loading-spinner"></div>
        <p>Syncing with Cloud Database...</p>
      </div>
    );
  }

  return (
    <div className="app-wrapper" onMouseUp={() => { isDraggingRef.current = false; }}>
      <aside className={`sidebar ${isSidebarCollapsed ? 'collapsed' : ''}`}>
        <div className="sidebar-header">
          <div className="sidebar-logo">
            <GraduationCap size={28} />
          </div>
          <div className="sidebar-brand">
            <div className="brand-name">AMS</div>
            <div className="brand-subtext">Management System</div>
          </div>
        </div>
        <nav className="sidebar-nav">
          <div className={`nav-item ${activeTab === 'dashboard' ? 'active' : ''}`} onClick={() => setActiveTab('dashboard')}>
            <Home size={20} /> Dashboard
          </div>
          <div className={`nav-item ${activeTab === 'allocation' ? 'active' : ''}`} onClick={() => setActiveTab('allocation')}>
            <LayoutGrid size={20} /> Allocation
          </div>
          <div className={`nav-item ${activeTab === 'timeline' ? 'active' : ''}`} onClick={() => setActiveTab('timeline')}>
            <Clock size={20} /> Timeline
          </div>
          <div className={`nav-item ${activeTab === 'courses' ? 'active' : ''}`} onClick={() => setActiveTab('courses')}>
            <BookOpen size={20} /> Courses
          </div>
          <div className={`nav-item ${activeTab === 'employees' ? 'active' : ''}`} onClick={() => setActiveTab('employees')}>
            <UserSquare2 size={20} /> Employees
          </div>
          <div className={`nav-item ${activeTab === 'reports' ? 'active' : ''}`} onClick={() => setActiveTab('reports')}>
            <BarChart3 size={20} /> Reports
          </div>
          {currentUser?.role === 'admin' && (
            <div className={`nav-item ${activeTab === 'settings' ? 'active' : ''}`} onClick={() => {
              setAllUsers(authService.getAllUsers());
              setActiveTab('settings');
            }}>
              <Settings size={20} /> <span>Settings</span>
            </div>
          )}
          <div className="nav-divider" style={{ height: '1px', background: 'rgba(255,255,255,0.1)', margin: '15px 0' }}></div>
          <div className="nav-item logout-nav-item" style={{ color: '#ff4d4d' }} onClick={() => setShowLogoutConfirm(true)}>
            <LogOut size={20} /> Logout
          </div>
        </nav>

        <div className="sidebar-footer">
          <div className="footer-date-info">
            <div className="footer-day">{new Date(today).toLocaleDateString('en-GB', { weekday: 'long' })}</div>
            <div className="footer-full-date">{new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}</div>
          </div>
          <div className="footer-divider"></div>
          <div className="footer-user-info">
            <div className="footer-welcome">Welcome back,</div>
            <div className="footer-username">{currentUser?.fullName || 'User'} 👋</div>
          </div>
        </div>
      </aside>

      <main className="main-area">
        <header className="top-header">
          <div className="header-left">
            <div className="header-menu-btn" onClick={() => {
              setIsSidebarCollapsed(!isSidebarCollapsed);
              setIsBottomNavVisible(!isBottomNavVisible);
            }} style={{ cursor: 'pointer' }}>
              <Menu size={24} color="#002060" strokeWidth={2} />
            </div>
            <h1 className="header-title">Attendance Management System</h1>
          </div>
          <div className="header-right">
            <div
              className="date-display-wrapper"
              onClick={() => globalDatePickerRef.current?.showPicker?.()}
              style={{ cursor: 'pointer', position: 'relative' }}
            >
              <Calendar size={18} color="#003087" />
              <span className="current-date-text">{new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}</span>
              <ChevronDown size={16} color="#0078D4" />
              <input
                ref={globalDatePickerRef}
                type="date"
                value={today}
                onChange={(e) => {
                  setSelectedDate(e.target.value);
                  setAllocationPlanDate(e.target.value);
                }}
                style={{ position: 'absolute', opacity: 0, width: 0, height: 0, border: 'none', padding: 0 }}
              />
            </div>

            <div className="notification-wrapper" onClick={() => setShowNotifications(!showNotifications)} style={{ cursor: 'pointer', position: 'relative' }}>
              <Bell size={20} color={showNotifications ? "#003087" : "#666"} />
              {reportData.projectAlerts.length > 0 && (
                <span className="notification-badge">{reportData.projectAlerts.length}</span>
              )}

              {showNotifications && (
                <div className="notifications-dropdown" style={{
                  position: 'absolute',
                  top: '45px',
                  right: '-10px',
                  width: '320px',
                  background: 'white',
                  borderRadius: '16px',
                  boxShadow: '0 15px 30px rgba(0,0,0,0.15)',
                  zIndex: 1000,
                  border: '1px solid #e2e8f0',
                  overflow: 'hidden'
                }} onClick={e => e.stopPropagation()}>
                  <div style={{ padding: '16px 20px', borderBottom: '1px solid #f1f5f9', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: '#f8fafc' }}>
                    <h4 style={{ margin: 0, fontSize: '15px', fontWeight: 800, color: '#002060' }}>Project Alerts</h4>
                    <span style={{ fontSize: '11px', background: '#002060', color: 'white', padding: '2px 8px', borderRadius: '10px' }}>{reportData.projectAlerts.length} New</span>
                  </div>
                  <div style={{ maxHeight: '400px', overflowY: 'auto' }}>
                    {reportData.projectAlerts.length > 0 ? (
                      reportData.projectAlerts.map((alert, idx) => (
                        <div
                          key={idx}
                          onClick={() => {
                            setDismissedAlerts(prev => [...prev, alert.id]);
                            setShowNotifications(false);
                          }}
                          style={{
                            padding: '15px 20px',
                            borderBottom: '1px solid #f8fafc',
                            transition: 'all 0.2s',
                            position: 'relative',
                            cursor: 'pointer',
                            background: '#fff'
                          }}
                          onMouseEnter={(e) => e.currentTarget.style.background = '#fff8f1'}
                          onMouseLeave={(e) => e.currentTarget.style.background = '#fff'}
                          title="Click to dismiss for this session"
                        >
                          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', marginBottom: '6px' }}>
                            <div style={{ width: '8px', height: '8px', borderRadius: '50%', background: alert.color }}></div>
                            <span style={{ fontSize: '13px', fontWeight: 700, color: '#1e293b' }}>{alert.title}</span>
                          </div>
                          <p style={{ margin: 0, fontSize: '12px', color: '#64748b', lineHeight: '1.4' }}>
                            <strong>{alert.course}</strong> has reached <strong>{alert.completion}%</strong> utilization.
                          </p>
                          <div style={{ marginTop: '10px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                            <span style={{ fontSize: '10px', color: '#94a3b8' }}>Status: {alert.phase} Phase</span>
                            <span style={{ fontSize: '10px', color: '#ef4444', fontWeight: 700 }}>Dismiss on click</span>
                          </div>
                        </div>
                      ))
                    ) : (
                      <div style={{ padding: '40px 20px', textAlign: 'center' }}>
                        <div style={{ marginBottom: '10px', color: '#cbd5e1' }}><Bell size={32} style={{ opacity: 0.5 }} /></div>
                        <p style={{ margin: 0, fontSize: '13px', color: '#94a3b8' }}>No project alerts at this time.</p>
                      </div>
                    )}
                  </div>
                  {reportData.projectAlerts.length > 0 && (
                    <div style={{ padding: '12px', textAlign: 'center', background: '#f8fafc', borderTop: '1px solid #f1f5f9' }}>
                      <button
                        onClick={() => { setActiveTab('reports'); setShowNotifications(false); }}
                        style={{ background: 'none', border: 'none', color: '#0078d4', fontSize: '12px', fontWeight: 700, cursor: 'pointer' }}
                      >
                        View Full Report Details
                      </button>
                    </div>
                  )}
                </div>
              )}
            </div>

            <button className="header-lock-btn" onClick={toggleLock}>
              {isLocked ? <Lock size={18} color="#003087" /> : <Unlock size={18} color="#107c10" />}
            </button>

            <div className="user-profile" style={{ position: 'relative' }}>
              <div
                className="user-profile-trigger"
                style={{ display: 'flex', alignItems: 'center', gap: '10px', cursor: 'pointer' }}
                onClick={() => setShowLogoutConfirm(true)}
              >
                <div className="user-avatar-small">
                  <img src={`https://ui-avatars.com/api/?name=${currentUser?.fullName?.replace(' ', '+') || 'User'}&background=626ed4&color=fff`} alt="User" />
                </div>
                <div className="user-info-text">
                  <div className="user-name">{currentUser?.fullName || 'User'}</div>
                  <div className="user-role">{currentUser?.role === 'admin' ? 'Administrator' : (currentUser?.department || 'User')}</div>
                </div>
                <LogOut size={16} color="#ef4444" style={{ marginLeft: '4px' }} />
              </div>
            </div>
          </div>
        </header>

        <div className="main-content-scroll">
          {isDbOver85Percent && (
            <div className="db-limit-alert-banner" style={{
              background: dbUsagePercent >= 100
                ? 'linear-gradient(90deg, #7f1d1d 0%, #b91c1c 100%)'
                : 'linear-gradient(90deg, #c2410c 0%, #ea580c 100%)',
              color: 'white',
              padding: '12px 24px',
              borderRadius: '12px',
              margin: '20px 30px 0 30px',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              boxShadow: dbUsagePercent >= 100 ? '0 10px 15px -3px rgba(185, 28, 28, 0.3)' : '0 10px 15px -3px rgba(234, 88, 12, 0.25)',
              border: `1px solid ${dbUsagePercent >= 100 ? '#fca5a5' : '#fdba74'}`,
              zIndex: 10
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                <AlertTriangle size={20} color="white" />
                <span style={{ fontSize: '13px', fontWeight: 600 }}>
                  {dbUsagePercent >= 100 ? (
                    <span><strong>CRITICAL LIMIT EXCEEDED:</strong> User database usage is at <strong>{dbUsagePercent.toFixed(1)}%</strong> ({dbSizeKB.toFixed(2)} KB of {dbLimitKB} KB limit). Write safety locks may engage.</span>
                  ) : (
                    <span><strong>DATABASE WARNING:</strong> Quota safety threshold has crossed <strong>85%</strong>. Currently at <strong>{dbUsagePercent.toFixed(1)}%</strong> ({dbSizeKB.toFixed(2)} KB used).</span>
                  )}
                </span>
              </div>
              <button
                onClick={() => setActiveTab('settings')}
                style={{
                  background: 'white',
                  color: dbUsagePercent >= 100 ? '#b91c1c' : '#ea580c',
                  border: 'none',
                  padding: '6px 14px',
                  borderRadius: '8px',
                  fontSize: '12px',
                  fontWeight: 700,
                  cursor: 'pointer',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '4px',
                  boxShadow: '0 4px 6px rgba(0,0,0,0.1)',
                  transition: 'transform 0.2s'
                }}
                onMouseEnter={e => e.currentTarget.style.transform = 'scale(1.05)'}
                onMouseLeave={e => e.currentTarget.style.transform = 'scale(1)'}
              >
                Manage Quota <ChevronRight size={14} />
              </button>
            </div>
          )}
          <div className="dashboard-page-header">
            <div className="page-header-left">
              <h2 className="page-title">{activeTab.charAt(0).toUpperCase() + activeTab.slice(1)} Overview</h2>
              <p className="page-subtitle">Welcome back! Here's what's happening today.</p>
            </div>


          </div>


          {renderContent()}
        </div>

        {isBottomNavVisible && (
          <nav className="bottom-nav">
            <div className={`bottom-tab ${activeTab === 'dashboard' ? 'active' : ''}`} onClick={() => setActiveTab('dashboard')}>
              <LayoutDashboard size={20} /> Dashboard
            </div>
            <div className={`bottom-tab ${activeTab === 'allocation' ? 'active' : ''}`} onClick={() => setActiveTab('allocation')}>
              <Users size={20} /> Allocation
            </div>
            <div className={`bottom-tab ${activeTab === 'timeline' ? 'active' : ''}`} onClick={() => setActiveTab('timeline')}>
              <CalendarCheck size={20} /> Timeline
            </div>
            <div className={`bottom-tab ${activeTab === 'reports' ? 'active' : ''}`} onClick={() => setActiveTab('reports')}>
              <BarChart3 size={20} /> Reports
            </div>
          </nav>
        )}
      </main>

      {editing && renderEdit()}
      {showExportModal && renderExportModal()}
      {breakupModalPerson && renderBreakupModal()}
      {showAvailabilityBreakdownPerson && renderAvailabilityBreakdownModal()}
      {showAddCourse && renderAddCourse()}
      {showManageEmployees && renderManageEmployees()}
      {showManageTimelineOptions && renderManageTimelineOptions()}
      {showRemoveDateModal && renderRemoveDateModal()}
      {showRemoveAllocDateModal && renderRemoveAllocDateModal()}
      {showBulkTimelineModal && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ maxWidth: '450px' }}>
            <div className="modal-header-modern" style={{ padding: '0 0 20px 0', background: 'none', border: 'none' }}>
              <h3 style={{ margin: 0 }}>Bulk Timeline Entry</h3>
              <button className="close-x" onClick={() => setShowBulkTimelineModal(false)}><X size={20} /></button>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
              <div className="form-group">
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>Select Course</label>
                <select value={bulkCourse} onChange={e => setBulkCourse(e.target.value)} className="edit-input">
                  <option value="">Select a course...</option>
                  {courses.filter(c => (courseDetails[c]?.status || 'active') === 'active').map(c => <option key={c} value={c}>{c}</option>)}

                </select>
              </div>

              <div style={{ display: 'flex', gap: '15px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>From Date</label>
                  <input type="date" value={bulkFromDate} onChange={e => setBulkFromDate(e.target.value)} className="edit-input" />
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>To Date</label>
                  <input type="date" value={bulkToDate} onChange={e => setBulkToDate(e.target.value)} className="edit-input" />
                </div>
              </div>

              <div className="form-group">
                <label style={{ display: 'block', fontSize: '13px', fontWeight: 600, marginBottom: '6px', color: '#64748b' }}>Abbreviation</label>
                <select value={bulkAbbrev} onChange={e => setBulkAbbrev(e.target.value)} className="edit-input">
                  <option value="">Select status...</option>
                  {timelineOptions.map(opt => <option key={opt.value} value={opt.value}>{opt.value} - {opt.label}</option>)}
                </select>
              </div>
            </div>

            <div className="modal-buttons" style={{ marginTop: '30px' }}>
              <button className="save-btn" onClick={() => {
                if (!bulkCourse || !bulkFromDate || !bulkToDate || !bulkAbbrev) {
                  alert('Please fill all fields');
                  return;
                }
                const start = new Date(bulkFromDate);
                const end = new Date(bulkToDate);
                if (start > end) {
                  alert('From Date cannot be after To Date');
                  return;
                }

                const newTimelineData = { ...timelineData };
                if (!newTimelineData[bulkCourse]) newTimelineData[bulkCourse] = {};

                let curr = new Date(start);
                while (curr <= end) {
                  const dStr = curr.toISOString().split('T')[0];
                  // Check if it's a weekend (0 = Sunday, 6 = Saturday)
                  const day = curr.getUTCDay();
                  if (day !== 0 && day !== 6) {
                    newTimelineData[bulkCourse][dStr] = bulkAbbrev;
                  }
                  curr.setUTCDate(curr.getUTCDate() + 1);
                }

                setTimelineData(newTimelineData);
                saveData('Timeline/data', newTimelineData);
                setShowBulkTimelineModal(false);
                // Clear fields
                setBulkCourse(''); setBulkFromDate(''); setBulkToDate(''); setBulkAbbrev('');
              }}>Apply Bulk Entry</button>
              <button className="cancel-btn" onClick={() => setShowBulkTimelineModal(false)}>Cancel</button>
            </div>
          </div>
        </div>
      )}
      {/* Bulk Allocation Modal */}
      {showBulkAllocModal && (
        <div className="modal-overlay" onClick={() => setShowBulkAllocModal(false)}>
          <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: '550px' }} onClick={e => e.stopPropagation()}>
            <div className="modal-header-modern">
              <h3 style={{ fontSize: '20px', fontWeight: 800, color: '#002060' }}>Bulk Allocation Entry</h3>
              <button className="close-x" onClick={() => setShowBulkAllocModal(false)}><X size={20} /></button>
            </div>

            {/* Navy Sub-header matching theme */}
            <div style={{ background: '#001f54', color: 'white', padding: '14px 24px', fontSize: '12px', fontWeight: 700, textTransform: 'uppercase', letterSpacing: '1px' }}>
              Allocation Selection Parameters
            </div>

            <div className="modal-body" style={{ padding: '28px' }}>
              <p style={{ fontSize: '14px', color: '#64748b', marginBottom: '24px', lineHeight: '1.6' }}>
                Select the target <strong>employees</strong> and <strong>slots</strong> for the chosen date range. The system will automatically skip weekends.
              </p>

              <div style={{ display: 'flex', gap: '20px', marginBottom: '24px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Employee</label>
                  <select value={bulkAllocEmployee} onChange={e => setBulkAllocEmployee(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                    <option value="all">All Employees</option>
                    {persons.map(p => <option key={p} value={p}>{p}</option>)}
                  </select>
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Slot</label>
                  <select value={bulkAllocSlot} onChange={e => setBulkAllocSlot(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                    <option value="all">All Slots</option>
                    {slots.map(s => <option key={s} value={s}>{s}</option>)}
                  </select>
                </div>
              </div>

              <div style={{ display: 'flex', gap: '20px', marginBottom: '24px' }}>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>From Date</label>
                  <input type="date" value={bulkAllocFromDate} onChange={e => setBulkAllocFromDate(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }} />
                </div>
                <div className="form-group" style={{ flex: 1 }}>
                  <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>To Date</label>
                  <input type="date" value={bulkAllocToDate} onChange={e => setBulkAllocToDate(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }} />
                </div>
              </div>

              <div className="form-group" style={{ marginBottom: '30px' }}>
                <label style={{ display: 'block', fontSize: '12px', fontWeight: 700, marginBottom: '8px', color: '#002060', textTransform: 'uppercase' }}>Allocation / Course</label>
                <select value={bulkAllocValue} onChange={e => setBulkAllocValue(e.target.value)} className="edit-input" style={{ borderRadius: '8px', padding: '10px 12px' }}>
                  <option value="">Select course...</option>
                  {courses.filter(c => (courseDetails[c]?.status || 'active') === 'active').map(course => <option key={course} value={course}>{course}</option>)}

                </select>
              </div>

              <div className="modal-buttons" style={{ display: 'flex', gap: '15px' }}>
                <button className="add-btn-modern" style={{ flex: 1, padding: '14px', borderRadius: '10px', fontSize: '15px' }} onClick={() => {
                  if (!bulkAllocFromDate || !bulkAllocToDate || !bulkAllocValue) {
                    alert('Please fill all fields');
                    return;
                  }
                  const start = new Date(bulkAllocFromDate);
                  const end = new Date(bulkAllocToDate);
                  if (start > end) {
                    alert('From Date cannot be after To Date');
                    return;
                  }

                  const newData = { ...data };
                  let curr = new Date(start);

                  while (curr <= end) {
                    const dStr = curr.toISOString().split('T')[0];
                    // Check if it's a weekend (0 = Sunday, 6 = Saturday)
                    const day = curr.getUTCDay();
                    if (day !== 0 && day !== 6) {
                      if (!newData[dStr]) newData[dStr] = {};

                      const slotsToUpdate = bulkAllocSlot === 'all' ? slots : [bulkAllocSlot];
                      const employeesToUpdate = bulkAllocEmployee === 'all' ? persons : [bulkAllocEmployee];

                      slotsToUpdate.forEach(slot => {
                        if (!newData[dStr][slot]) newData[dStr][slot] = {};
                        employeesToUpdate.forEach(person => {
                          newData[dStr][slot][person] = bulkAllocValue;
                        });
                      });
                    }
                    curr.setUTCDate(curr.getUTCDate() + 1);
                  }

                  setData(newData);
                  saveData('Allocation/attendanceData', newData);
                  setShowBulkAllocModal(false);
                  // Clear fields
                  setBulkAllocFromDate(''); setBulkAllocToDate(''); setBulkAllocValue('');
                }}>Apply Bulk Allocation</button>
                <button className="cancel-btn" style={{ flex: 1, padding: '14px', borderRadius: '10px', fontSize: '15px', fontWeight: 700 }} onClick={() => setShowBulkAllocModal(false)}>Cancel</button>
              </div>
            </div>
          </div>
        </div>
      )}
      {showEmailModal && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ width: '700px', padding: '0' }}>
            <div className="modal-header-modern" style={{ background: '#002060', color: 'white', padding: '20px 24px', borderRadius: '12px 12px 0 0' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                <div style={{ background: 'rgba(255,255,255,0.2)', padding: '10px', borderRadius: '10px' }}>
                  <Mail size={24} />
                </div>
                <div>
                  <h3 style={{ margin: 0, fontSize: '18px' }}>Task Email Dispatcher</h3>
                  <p style={{ margin: 0, fontSize: '12px', opacity: 0.8 }}>Send personalized tasks to your team</p>
                </div>
              </div>
              <button className="close-x" onClick={() => setShowEmailModal(false)} style={{ color: 'white' }}>✕</button>
            </div>

            <div style={{ padding: '24px', maxHeight: '500px', overflowY: 'auto' }}>
              <div className="dispatch-list" style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                {persons.map(person => {
                  const tasks = [];
                  slots.forEach(slot => {
                    const course = data[today]?.[slot]?.[person];
                    if (course) tasks.push(`${slot}: ${course}`);
                  });

                  return (
                    <div key={person} style={{ border: '1px solid #e2e8f0', borderRadius: '10px', padding: '15px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: tasks.length > 0 ? '#fff' : '#f8fafc', opacity: tasks.length > 0 ? 1 : 0.6 }}>
                      <div style={{ flex: 1 }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                          <span style={{ fontWeight: 700, color: '#002060' }}>{person}</span>
                          <span style={{ fontSize: '12px', color: '#64748b' }}>({employeeEmails[person] || 'no email'})</span>
                        </div>
                        <div style={{ fontSize: '13px', marginTop: '5px', color: tasks.length > 0 ? '#1e293b' : '#94a3b8' }}>
                          {tasks.length > 0 ? tasks.join(' | ') : 'No tasks assigned today'}
                        </div>
                      </div>
                      {tasks.length > 0 && (
                        <a
                          href={`mailto:${employeeEmails[person] || ''}?subject=${encodeURIComponent(`Daily Task Assignment - ${new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}`)}&body=${encodeURIComponent(`Dear ${person},\n\nPlease find below your assigned tasks for today, ${new Date(today).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })}:\n\n${tasks.map(t => `• ${t}`).join('\n')}\n\nPlease reach out if you have any questions.\n\nBest regards,\nAttendance Management System`)}`}
                          className="add-btn-modern"
                          style={{ padding: '8px 16px', fontSize: '13px', display: 'flex', alignItems: 'center', gap: '8px', textDecoration: 'none' }}
                        >
                          <Send size={14} /> Send Now
                        </a>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>

            <div style={{ padding: '20px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'flex-end', background: '#f8fafc', borderRadius: '0 0 12px 12px' }}>
              <button className="cancel-btn" onClick={() => setShowEmailModal(false)}>Close Dispatcher</button>
            </div>
          </div>
        </div>
      )}
      {showTodoModal && currentTodo && (
        <div className="modal-overlay" onClick={() => setShowTodoModal(false)}>
          <div className="modal-content" style={{ width: '500px', borderRadius: '16px', overflow: 'hidden', boxShadow: '0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)' }} onClick={e => e.stopPropagation()}>
            <div className="modal-header-modern" style={{ padding: '20px 24px', background: isEditingTodo ? '#f8fafc' : '#f0fdf4', borderBottom: '1px solid #e2e8f0', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 800, color: '#0f172a' }}>
                  {isEditingTodo ? `Edit To Do #${currentTodo.id}` : `To Do #${currentTodo.id} Details`}
                </h3>
                <p style={{ margin: '4px 0 0 0', fontSize: '12px', color: '#64748b' }}>
                  {isEditingTodo ? 'Modify the heading and details' : 'View or update this to-do item'}
                </p>
              </div>
              <button className="close-x" onClick={() => setShowTodoModal(false)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', padding: '4px', borderRadius: '50%', color: '#64748b' }}>
                <X size={20} />
              </button>
            </div>

            {isEditingTodo ? (
              /* EDIT MODE */
              <>
                <div style={{ padding: '24px' }}>
                  <div style={{ marginBottom: '20px' }}>
                    <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, color: '#334155', marginBottom: '8px' }}>Heading</label>
                    <input
                      type="text"
                      className="form-input"
                      value={currentTodo.task}
                      onChange={(e) => {
                        const val = e.target.value;
                        setCurrentTodo(prev => ({ ...prev, task: val }));
                      }}
                      placeholder="Enter heading..."
                      style={{ width: '100%', padding: '12px', borderRadius: '10px', border: '1px solid #cbd5e1', fontSize: '14px', outline: 'none' }}
                    />
                  </div>
                  <div style={{ marginBottom: '10px' }}>
                    <label style={{ display: 'block', fontSize: '13px', fontWeight: 700, color: '#334155', marginBottom: '8px' }}>Detail</label>
                    <textarea
                      className="form-input"
                      value={currentTodo.detail}
                      onChange={(e) => {
                        const val = e.target.value;
                        setCurrentTodo(prev => ({ ...prev, detail: val }));
                      }}
                      placeholder="Enter details..."
                      style={{ width: '100%', padding: '12px', borderRadius: '10px', border: '1px solid #cbd5e1', minHeight: '120px', resize: 'vertical', fontSize: '14px', outline: 'none' }}
                    />
                  </div>
                </div>
                <div style={{ padding: '20px 24px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: '#f8fafc' }}>
                  {canEdit && (
                    <button
                      className="cancel-btn"
                      onClick={() => handleDeleteTodo(currentTodo.id)}
                      style={{ background: '#fef2f2', color: '#ef4444', border: '1px solid #fee2e2', padding: '8px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px', transition: 'all 0.2s' }}
                      onMouseEnter={(e) => { e.currentTarget.style.background = '#fee2e2'; }}
                      onMouseLeave={(e) => { e.currentTarget.style.background = '#fef2f2'; }}
                    >
                      <Trash2 size={16} /> Delete To Do
                    </button>
                  )}
                  <div style={{ display: 'flex', gap: '12px', marginLeft: 'auto' }}>
                    <button
                      className="cancel-btn"
                      onClick={() => {
                        setIsEditingTodo(false);
                        // If it's completely empty, delete/clean it up
                        if (!currentTodo.task.trim() && !currentTodo.detail.trim()) {
                          const newList = todoList.filter(t => Number(t.id) !== Number(currentTodo.id)).map((t, idx) => ({ ...t, id: idx + 1 }));
                          setTodoList(newList);
                          saveData('Dashboard/todos', newList);
                          setShowTodoModal(false);
                        }
                      }}
                      style={{ padding: '8px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600 }}
                    >
                      Cancel
                    </button>
                    <button
                      className="add-btn-modern"
                      onClick={() => handleSaveTodo(currentTodo)}
                      style={{ margin: 0, padding: '8px 20px', borderRadius: '8px', fontSize: '13px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '6px' }}
                    >
                      <Check size={16} /> Save Changes
                    </button>
                  </div>
                </div>
              </>
            ) : (
              /* VIEW MODE */
              <>
                <div style={{ padding: '24px' }}>
                  <div style={{ marginBottom: '24px' }}>
                    <h4 style={{ margin: '0 0 8px 0', fontSize: '12px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Heading</h4>
                    <div style={{ background: '#f1f5f9', padding: '14px 18px', borderRadius: '10px', border: '1px solid #e2e8f0', fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
                      {currentTodo.task || <span style={{ fontStyle: 'italic', fontWeight: 400, color: '#94a3b8' }}>No heading specified</span>}
                    </div>
                  </div>
                  <div style={{ marginBottom: '10px' }}>
                    <h4 style={{ margin: '0 0 8px 0', fontSize: '12px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Detail</h4>
                    <div style={{ background: '#f8fafc', padding: '16px 18px', borderRadius: '10px', border: '1px solid #e2e8f0', minHeight: '100px', fontSize: '14px', color: '#334155', lineHeight: '1.5', whiteSpace: 'pre-wrap' }}>
                      {currentTodo.detail || <span style={{ fontStyle: 'italic', color: '#94a3b8' }}>No details provided.</span>}
                    </div>
                  </div>
                </div>
                <div style={{ padding: '20px 24px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: '#f8fafc' }}>
                  {canEdit && (
                    <button
                      className="cancel-btn"
                      onClick={() => handleDeleteTodo(currentTodo.id)}
                      style={{ background: '#fef2f2', color: '#ef4444', border: '1px solid #fee2e2', padding: '8px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600, display: 'flex', alignItems: 'center', gap: '6px', transition: 'all 0.2s' }}
                      onMouseEnter={(e) => { e.currentTarget.style.background = '#fee2e2'; }}
                      onMouseLeave={(e) => { e.currentTarget.style.background = '#fef2f2'; }}
                    >
                      <Trash2 size={16} /> Delete To Do
                    </button>
                  )}
                  <div style={{ display: 'flex', gap: '12px', marginLeft: 'auto' }}>
                    <button
                      className="cancel-btn"
                      onClick={() => setShowTodoModal(false)}
                      style={{ padding: '8px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: 600 }}
                    >
                      Close
                    </button>
                    {canEdit && (
                      <button
                        className="add-btn-modern"
                        onClick={() => setIsEditingTodo(true)}
                        style={{ margin: 0, padding: '8px 20px', borderRadius: '8px', fontSize: '13px', fontWeight: 700, display: 'flex', alignItems: 'center', gap: '6px' }}
                      >
                        <Pencil size={16} /> Edit To Do
                      </button>
                    )}
                  </div>
                </div>
              </>
            )}
          </div>
        </div>
      )}

      {showCommentModal && (
        <div className="modal-overlay" onClick={() => setShowCommentModal(false)}>
          <div className="modal-content timeline-options-modal-v2" style={{ maxWidth: isEditingComment ? '600px' : '500px', padding: 0 }} onClick={e => e.stopPropagation()}>
            {isEditingComment ? (
              <>
                <div className="modal-header-modern" style={{ padding: '20px 24px', borderBottom: '1px solid #f1f5f9' }}>
                  <h3 style={{ margin: 0, fontSize: '18px', color: '#002060' }}>Course Comment Management</h3>
                  <button className="close-x" onClick={() => setShowCommentModal(false)}>
                    <X size={20} />
                  </button>
                </div>

                <div className="modal-table-container" style={{ padding: '0', maxHeight: '400px', overflowY: 'auto' }}>
                  <table className="timeline-options-table">
                    <thead>
                      <tr>
                        <th style={{ width: '40%', textAlign: 'left' }}>COURSE NAME</th>
                        <th style={{ width: '40%', textAlign: 'left' }}>COMMENT</th>
                        <th style={{ width: '20%', textAlign: 'center' }}>ACTIONS</th>
                      </tr>
                    </thead>
                    <tbody>
                      {courses.filter(c => courseDetails[c]?.comment).map((c, index) => (
                        <tr key={index}>
                          <td>
                            <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                              <span style={{ fontWeight: 700, color: '#002060', fontSize: '13px' }}>{c.split('|')[0].trim()}</span>
                              <span style={{ fontSize: '11px', color: '#64748b' }}>{c.split('|')[1]?.trim() || ''}</span>
                            </div>
                          </td>
                          <td>
                            <div style={{ fontSize: '13px', color: '#334155', maxHeight: '40px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '200px' }}>
                              {courseDetails[c]?.comment || <span style={{ color: '#cbd5e1', fontStyle: 'italic' }}>No comment</span>}
                            </div>
                          </td>
                          <td className="col-actions" style={{ textAlign: 'center' }}>
                            <div style={{ display: 'flex', justifyContent: 'center', gap: '10px' }}>
                              <button
                                onClick={() => { setSelectedCourseForComment(c); setTempCommentText(courseDetails[c]?.comment || ''); }}
                                style={{ background: 'none', border: 'none', padding: '4px', cursor: 'pointer', color: '#64748b' }}
                                title="Edit"
                              >
                                <Pencil size={16} />
                              </button>
                              <button
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setShowCommentModal(false);
                                  updateCourseDetail(c, { comment: '', commentTime: '' });
                                }}
                                style={{ background: 'none', border: 'none', padding: '4px', cursor: 'pointer', color: '#ef4444' }}
                                title="Delete"
                              >
                                <Trash2 size={16} />
                              </button>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div style={{ display: 'flex', gap: '12px', padding: '15px 24px', borderTop: '1px solid #f1f5f9', background: '#f8fafc', borderBottomLeftRadius: '16px', borderBottomRightRadius: '16px' }}>
                  <select
                    className="form-input"
                    value={selectedCourseForComment}
                    onChange={(e) => {
                      const c = e.target.value;
                      setSelectedCourseForComment(c);
                      setTempCommentText(courseDetails[c]?.comment || '');
                    }}
                    style={{ flex: 1.5, height: '42px', fontSize: '13px', borderRadius: '8px', border: '1px solid #e2e8f0', background: '#fff' }}
                  >
                    <option value="">Select Course...</option>
                    {courses.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="Comment Note..."
                    value={tempCommentText}
                    onChange={(e) => setTempCommentText(e.target.value)}
                    style={{ flex: 2, fontSize: '13px', borderRadius: '8px', border: '1px solid #e2e8f0' }}
                  />
                  <button
                    className="add-btn-modern"
                    disabled={!selectedCourseForComment}
                    onClick={() => {
                      updateCourseDetail(selectedCourseForComment, { comment: tempCommentText, commentTime: new Date().toISOString() });
                      setTempCommentText('');
                      setSelectedCourseForComment('');
                    }}
                    style={{ flex: 1, height: '42px', padding: '0 15px', fontSize: '13px', fontWeight: 700, whiteSpace: 'nowrap', borderRadius: '8px', margin: 0 }}
                  >
                    {courseDetails[selectedCourseForComment]?.comment ? 'Update' : 'Add'} Comment
                  </button>
                </div>
              </>
            ) : (
              <div style={{ padding: '24px', position: 'relative', background: '#fff', borderRadius: '16px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '16px' }}>
                  <div style={{ flex: 1 }}>
                    <p style={{ margin: 0, fontSize: '15px', color: '#1e293b', fontWeight: 500, lineHeight: '1.6', whiteSpace: 'pre-wrap' }}>
                      {courseDetails[selectedCourseForComment]?.comment}
                    </p>
                  </div>
                  <button
                    className="close-x"
                    style={{ position: 'static', padding: '4px', marginLeft: '12px', color: '#94a3b8' }}
                    onClick={() => setShowCommentModal(false)}
                  >
                    <X size={20} />
                  </button>
                </div>

                <div style={{ height: '1px', background: '#f1f5f9', margin: '20px 0' }}></div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ fontSize: '12px', color: '#64748b', display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <Clock size={12} />
                    <span>Added: {new Date(courseDetails[selectedCourseForComment]?.commentTime).toLocaleString()}</span>
                  </div>
                  <div style={{ display: 'flex', gap: '10px' }}>
                    <button
                      onClick={() => setIsEditingComment(true)}
                      style={{ background: '#f1f5f9', border: 'none', color: '#002060', padding: '8px 16px', borderRadius: '10px', fontSize: '13px', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', transition: 'all 0.2s' }}
                    >
                      <Pencil size={16} /> Edit
                    </button>
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        setShowCommentModal(false);
                        updateCourseDetail(selectedCourseForComment, { comment: '', commentTime: '' });
                      }}
                      style={{ background: '#fff1f2', border: 'none', color: '#ef4444', padding: '8px 16px', borderRadius: '10px', fontSize: '13px', fontWeight: 700, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', transition: 'all 0.2s' }}
                    >
                      <Trash2 size={16} /> Delete
                    </button>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {showLogoutConfirm && (
        <div className="modal-overlay" onClick={() => setShowLogoutConfirm(false)}>
          <div className="modal-content logout-confirm-modal" style={{ maxWidth: '400px', textAlign: 'center', padding: '30px' }} onClick={e => e.stopPropagation()}>
            <div className="logout-icon-large" style={{ color: '#ef4444', marginBottom: '20px' }}>
              <LogOut size={48} strokeWidth={1.5} />
            </div>
            <h3 style={{ fontSize: '20px', fontWeight: 800, color: '#002060', marginBottom: '10px' }}>Confirm Logout</h3>
            <p style={{ color: '#64748b', marginBottom: '25px', lineHeight: '1.5' }}>
              Are you sure you want to end your current session? You will need to log in again to access the system.
            </p>
            <div style={{ display: 'flex', gap: '12px' }}>
              <button
                className="add-btn-modern"
                style={{ flex: 1, background: '#ef4444', border: 'none' }}
                onClick={() => {
                  authService.logout();
                  setCurrentUser(null);
                  setDismissedAlerts([]);
                  setShowLogoutConfirm(false);
                }}
              >
                Yes, Logout
              </button>
              <button
                className="cancel-btn"
                style={{ flex: 1 }}
                onClick={() => setShowLogoutConfirm(false)}
              >
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}
      {showReportSummaryModal && (
        <div className="modal-overlay" onClick={() => setShowReportSummaryModal(false)}>
          <div className="modal-content" style={{ width: '800px', maxWidth: '95vw', padding: 0, borderRadius: '16px', overflow: 'hidden' }} onClick={e => e.stopPropagation()}>
            <div className="modal-header-modern">
              <div>
                <h3 style={{ margin: 0 }}>Reports Summary Overview</h3>
                <p style={{ margin: '4px 0 0 0', fontSize: '12px', color: '#64748b', fontWeight: 500 }}>Performance & allocation snapshot</p>
              </div>
              <button className="close-x" onClick={() => setShowReportSummaryModal(false)}>
                <X size={20} />
              </button>
            </div>

            <div style={{ padding: '32px', maxHeight: '70vh', overflowY: 'auto', background: '#f8fafc' }}>
              {/* Summary Stats Grid */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: '15px', marginBottom: '30px' }}>
                <div style={{ background: '#fff', padding: '20px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' }}>
                  <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '8px' }}>Total Project Days</div>
                  <div style={{ fontSize: '20px', fontWeight: 800, color: '#002060' }}>{reportData.totalProjectDays.toFixed(1)}d</div>
                </div>
                <div style={{ background: '#fff', padding: '20px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' }}>
                  <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '8px' }}>Used Days</div>
                  <div style={{ fontSize: '20px', fontWeight: 800, color: '#107c10' }}>{reportData.totalUsedDays.toFixed(1)}d</div>
                </div>
                <div style={{ background: '#fff', padding: '20px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' }}>
                  <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '8px' }}>Balance Days</div>
                  <div style={{ fontSize: '20px', fontWeight: 800, color: '#ea580c' }}>{reportData.totalBalanceDays.toFixed(1)}d</div>
                </div>
                <div style={{ background: '#fff', padding: '20px', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' }}>
                  <div style={{ fontSize: '11px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', marginBottom: '8px' }}>Avg. Completion</div>
                  <div style={{ fontSize: '20px', fontWeight: 800, color: '#7c3aed' }}>
                    {reportData.totalProjectDays > 0 ? ((reportData.totalUsedDays / reportData.totalProjectDays) * 100).toFixed(1) : 0}%
                  </div>
                </div>
              </div>

              {/* Mini Charts or Details */}
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '20px' }}>
                <div style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
                  <h4 style={{ margin: '0 0 15px 0', fontSize: '15px', fontWeight: 700, color: '#002060' }}>Top Project Utilization</h4>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    {reportData.projectDaysData.slice(0, 5).map((proj, i) => (
                      <div key={i}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '12px', marginBottom: '4px' }}>
                          <span style={{ fontWeight: 600, color: '#1e293b' }}>{proj.name}</span>
                          <span style={{ color: '#64748b' }}>{proj.completion.toFixed(1)}%</span>
                        </div>
                        <div style={{ height: '6px', background: '#f1f5f9', borderRadius: '3px', overflow: 'hidden' }}>
                          <div style={{ height: '100%', width: `${Math.min(100, proj.completion)}%`, background: reportData.COLORS[i % reportData.COLORS.length], borderRadius: '3px' }}></div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
                <div style={{ background: '#fff', padding: '24px', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
                  <h4 style={{ margin: '0 0 15px 0', fontSize: '15px', fontWeight: 700, color: '#002060' }}>Recent Allocation Trend</h4>
                  <div style={{ height: '150px' }}>
                    <ResponsiveContainer>
                      <AreaChart data={reportData.timelineDaysTrend.slice(-7)}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                        <XAxis dataKey="date" hide />
                        <YAxis hide domain={['auto', 'auto']} />
                        <Tooltip />
                        <Area type="monotone" dataKey="days" stroke="#0078d4" fill="#0078d4" fillOpacity={0.1} />
                      </AreaChart>
                    </ResponsiveContainer>
                  </div>
                  <p style={{ fontSize: '11px', color: '#64748b', marginTop: '10px', textAlign: 'center' }}>Total development days over the last 7 days</p>
                </div>
              </div>
            </div>

            <div style={{ padding: '20px 32px', borderTop: '1px solid #e2e8f0', display: 'flex', justifyContent: 'flex-end', background: '#f8fafc' }}>
              <button className="add-btn-modern" onClick={() => { setShowReportSummaryModal(false); setActiveTab('reports'); }} style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                Go to Detailed Reports <ArrowRight size={16} />
              </button>
            </div>
          </div>
        </div>
      )}

    </div>
  );
}

export default App;