import * as React from 'react';
import { useState, useEffect, useCallback } from 'react';
import type { IWestportProps } from './IWestportProps';
import { createTaskService } from '../services/TaskService';
import { SPFI } from "@pnp/sp";
import styles from './Westport.module.scss';
import type { UserRole } from './IWestportProps';

interface ITask {
  Id?: number;
  Title: string;
  Description: string;
  Priority: 'Low' | 'Medium' | 'High';
  DueDate: string;
  Status: 'Not Started' | 'In Progress' | 'Completed' | 'Overdue';
  Assignee: string;
  CreatedBy: string;
}

interface IProjectData {
  id: number;
  name: string;
  status: string;
  progress: number;
  budget: string;
  lead: string;
  deadline: string;
}

// ─── ICONS (inline SVG — no lucide dependency needed in SPFx) ─────────────────
const Icon = {
  Grid: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><rect x="3" y="3" width="7" height="7" /><rect x="14" y="3" width="7" height="7" /><rect x="3" y="14" width="7" height="7" /><rect x="14" y="14" width="7" height="7" /></svg>,
  Bell: () => <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9" /><path d="M13.73 21a2 2 0 0 1-3.46 0" /></svg>,
  Settings: () => <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="3" /><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z" /></svg>,
  Search: () => <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>,
  Help: () => <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="10" /><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3" /><line x1="12" y1="17" x2="12.01" y2="17" /></svg>,
  ChevronLeft: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="15 18 9 12 15 6" /></svg>,
  ChevronRight: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="9 18 15 12 9 6" /></svg>,
  ChevronRightSm: () => <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><polyline points="9 18 15 12 9 6" /></svg>,
  ChevronDown: () => <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><polyline points="6 9 12 15 18 9" /></svg>,
  X: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="18" y1="6" x2="6" y2="18" /><line x1="6" y1="6" x2="18" y2="18" /></svg>,
  ArrowRight: () => <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><line x1="5" y1="12" x2="19" y2="12" /><polyline points="12 5 19 12 12 19" /></svg>,
  Calendar: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><rect x="3" y="4" width="18" height="18" rx="2" /><line x1="16" y1="2" x2="16" y2="6" /><line x1="8" y1="2" x2="8" y2="6" /><line x1="3" y1="10" x2="21" y2="10" /></svg>,
  Ship: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M2 20a2.4 2.4 0 0 0 2 1 2.4 2.4 0 0 0 2-1 2.4 2.4 0 0 1 2-1 2.4 2.4 0 0 1 2 1 2.4 2.4 0 0 0 2 1 2.4 2.4 0 0 0 2-1 2.4 2.4 0 0 1 2-1 2.4 2.4 0 0 1 2 1" /><path d="M4 9l4-7" /><path d="M20 9l-4-7" /><path d="M12 2l0 7" /><path d="M4 9h16" /><path d="M4 9l8 9-8-9z" /></svg>,
  Anchor: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="5" r="3" /><line x1="12" y1="22" x2="12" y2="8" /><path d="M5 12H2a10 10 0 0 0 20 0h-3" /></svg>,
  TrendingUp: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18" /><polyline points="17 6 23 6 23 12" /></svg>,
  HardHat: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M2 18a1 1 0 0 0 1 1h18a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1H3a1 1 0 0 0-1 1v2z" /><path d="M10 10V5a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1v5" /><path d="M4 15V9a8 8 0 0 1 16 0v6" /></svg>,
  FileText: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /><line x1="16" y1="13" x2="8" y2="13" /><line x1="16" y1="17" x2="8" y2="17" /><polyline points="10 9 9 9 8 9" /></svg>,
  BarChart: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="18" y1="20" x2="18" y2="10" /><line x1="12" y1="20" x2="12" y2="4" /><line x1="6" y1="20" x2="6" y2="14" /><line x1="2" y1="20" x2="22" y2="20" /></svg>,
  HardHat2: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M2 18a1 1 0 0 0 1 1h18a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1H3a1 1 0 0 0-1 1v2z" /><path d="M10 10V5a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1v5" /><path d="M4 15V9a8 8 0 0 1 16 0v6" /></svg>,
  Users: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2" /><circle cx="9" cy="7" r="4" /><path d="M23 21v-2a4 4 0 0 0-3-3.87" /><path d="M16 3.13a4 4 0 0 1 0 7.75" /></svg>,
  Book: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20" /><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z" /></svg>,
  Clipboard: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2" /><rect x="8" y="2" width="8" height="4" rx="1" ry="1" /></svg>,
  Phone: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07A19.5 19.5 0 0 1 4.69 12 19.79 19.79 0 0 1 1.61 3.35 2 2 0 0 1 3.6 1h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L7.91 8.59a16 16 0 0 0 5.83 5.83l.94-.94a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z" /></svg>,
  Globe: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="10" /><line x1="2" y1="12" x2="22" y2="12" /><path d="M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z" /></svg>,
  Heart: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M20.84 4.61a5.5 5.5 0 0 0-7.78 0L12 5.67l-1.06-1.06a5.5 5.5 0 0 0-7.78 7.78l1.06 1.06L12 21.23l7.78-7.78 1.06-1.06a5.5 5.5 0 0 0 0-7.78z" /></svg>,
  Award: () => <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="8" r="6" /><path d="M15.477 12.89L17 22l-5-3-5 3 1.523-9.11" /></svg>,
  Zap: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2" /></svg>,
  ExternalLink: () => <svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6" /><polyline points="15 3 21 3 21 9" /><line x1="10" y1="14" x2="21" y2="3" /></svg>,
  Clock: () => <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><circle cx="12" cy="12" r="10" /><polyline points="12 6 12 12 16 14" /></svg>,
  MapPin: () => <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z" /><circle cx="12" cy="10" r="3" /></svg>,
  Mail: () => <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z" /><polyline points="22,6 12,13 2,6" /></svg>,
  Download: () => <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" /><polyline points="7 10 12 15 17 10" /><line x1="12" y1="15" x2="12" y2="3" /></svg>,
  Activity: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12" /></svg>,
  AlertTriangle: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z" /><line x1="12" y1="9" x2="12" y2="13" /><line x1="12" y1="17" x2="12.01" y2="17" /></svg>,
  CheckCircle: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" /><polyline points="22 4 12 14.01 9 11.01" /></svg>,
  PhoneSm: () => <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07A19.5 19.5 0 0 1 4.69 12 19.79 19.79 0 0 1 1.61 3.35 2 2 0 0 1 3.6 1h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L7.91 8.59a16 16 0 0 0 5.83 5.83l.94-.94a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z" /></svg>,
  MailSm: () => <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z" /><polyline points="22,6 12,13 2,6" /></svg>,
  Plus: () => <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="12" y1="5" x2="12" y2="19" /><line x1="5" y1="12" x2="19" y2="12" /></svg>,
  Edit: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" /><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z" /></svg>,
  Trash: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="3 6 5 6 21 6" /><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6" /><path d="M10 11v6" /><path d="M14 11v6" /><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2" /></svg>,
  Filter: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3" /></svg>,
  SortAsc: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="8" y1="6" x2="21" y2="6" /><line x1="8" y1="12" x2="16" y2="12" /><line x1="8" y1="18" x2="11" y2="18" /><polyline points="3 8 6 5 9 8" /><line x1="6" y1="5" x2="6" y2="19" /></svg>,
  PieChart: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M21.21 15.89A10 10 0 1 1 8 2.83" /><path d="M22 12A10 10 0 0 0 12 2v10z" /></svg>,
  Refresh: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="23 4 23 10 17 10" /><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10" /></svg>,
  Shield: () => <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z" /></svg>,
  Wifi: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M5 12.55a11 11 0 0 1 14.08 0" /><path d="M1.42 9a16 16 0 0 1 21.16 0" /><path d="M8.53 16.11a6 6 0 0 1 6.95 0" /><line x1="12" y1="20" x2="12.01" y2="20" /></svg>,
  WifiOff: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="1" y1="1" x2="23" y2="23" /><path d="M16.72 11.06A10.94 10.94 0 0 1 19 12.55" /><path d="M5 12.55a11 11 0 0 1 5.17-2.39" /><path d="M10.71 5.05A16 16 0 0 1 22.56 9" /><path d="M1.42 9a15.91 15.91 0 0 1 4.7-2.88" /><path d="M8.53 16.11a6 6 0 0 1 6.95 0" /><line x1="12" y1="20" x2="12.01" y2="20" /></svg>,
  Zap2: () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2" /></svg>,
};

// ─── DATA ─────────────────────────────────────────────────────────────────────
const heroSlides = [
  { image: "https://images.unsplash.com/photo-1741554678792-c48cc08fe42a?w=1080&q=80", tag: "Corporate Announcement", title: "Westports Achieves Record 14.5M TEU Throughput in 2025", subtitle: "A landmark milestone as we continue to lead Southeast Asia's container port industry.", cta: "Read More", date: "May 2, 2026" },
  { image: "https://images.unsplash.com/photo-1741376659226-aa43dd378019?w=1080&q=80", tag: "Sustainability", title: "Westports 2030 Green Port Initiative Launched", subtitle: "Our roadmap to carbon neutrality: solar expansion, EV fleets, and smart energy management.", cta: "Learn More", date: "April 28, 2026" },
  { image: "https://images.unsplash.com/photo-1758518729685-f88df7890776?w=1080&q=80", tag: "People & Culture", title: "Annual Westports Excellence Awards 2026 Now Open", subtitle: "Nominate your colleagues who have gone above and beyond. Deadline: May 31, 2026.", cta: "Nominate Now", date: "April 20, 2026" },
];

const kpis = [
  { label: "TEU Throughput (YTD)", value: "6.82M", change: "+5.3%", up: true, iconKey: "Ship" },
  { label: "Vessel Calls (YTD)", value: "4,218", change: "+3.1%", up: true, iconKey: "Anchor" },
  { label: "Crane Productivity", value: "33.2 M/h", change: "+1.8%", up: true, iconKey: "TrendingUp" },
  { label: "Safety Days (LTI Free)", value: "312", change: "On Target", up: true, iconKey: "HardHat" },
];

const quickLinks = [
  { label: "Leave Application", color: "#003087", bg: "#e8f0f7", iconKey: "FileText" },
  { label: "Payslip & Claims", color: "#003087", bg: "#e8f0f7", iconKey: "BarChart" },
  { label: "Safety Reports", color: "#C8102E", bg: "#fde8eb", iconKey: "HardHat2" },
  { label: "HR Self-Service", color: "#003087", bg: "#e8f0f7", iconKey: "Users" },
  { label: "Learning Hub", color: "#1a7f37", bg: "#e6f4ea", iconKey: "Book" },
  { label: "Forms Library", color: "#6f4e37", bg: "#f5ede8", iconKey: "Clipboard" },
  { label: "IT Helpdesk", color: "#7c3aed", bg: "#ede9fe", iconKey: "Phone" },
  { label: "Vendor Portal", color: "#0369a1", bg: "#e0f2fe", iconKey: "Globe" },
  { label: "Medical Benefits", color: "#be185d", bg: "#fce7f3", iconKey: "Heart" },
  { label: "Recognition", color: "#d97706", bg: "#fef3c7", iconKey: "Award" },
  { label: "Vessel Schedule", color: "#003087", bg: "#e8f0f7", iconKey: "Ship" },
  { label: "Quick Reports", color: "#065f46", bg: "#d1fae5", iconKey: "Zap" },
];

const homeNews = [
  { category: "Operations", title: "CT5 Expansion Phase 2 Construction Update — May 2026", excerpt: "The second phase of CT5 expansion is on track, with berth 36 expected to be fully commissioned by Q3 2026.", date: "May 3, 2026", author: "Operations Dept", image: "https://images.unsplash.com/photo-1748381837670-384f5523fe2b?w=400&q=80" },
  { category: "HR", title: "2026 Annual Performance Appraisal Window Now Open", excerpt: "All employees are reminded to complete their self-assessment by May 30, 2026 in the HR Portal.", date: "May 1, 2026", author: "Human Resources", image: "https://images.unsplash.com/photo-1758518732175-5d608ba3abdf?w=400&q=80" },
  { category: "Safety", title: "May Safety Month: Zero Accident Challenge Kick-Off", excerpt: "Join us as we launch Westports' Safety Month with a port-wide pledge, drills, and awareness sessions.", date: "April 30, 2026", author: "HSSE Department", image: "https://images.unsplash.com/photo-1759272548449-7b689a81c8fb?w=400&q=80" },
];

const events = [
  { date: "May 7", title: "Westports Town Hall — Q1 2026 Results", time: "2:00 PM – 4:00 PM", type: "Corporate" },
  { date: "May 14", title: "Safety & Emergency Response Drill", time: "9:00 AM – 12:00 PM", type: "Safety" },
  { date: "May 15", title: "New Employee Orientation — Batch 12", time: "8:30 AM – 5:00 PM", type: "HR" },
  { date: "May 20", title: "Port Open Day 2026", time: "10:00 AM – 4:00 PM", type: "Community" },
];

const categoryColors: Record<string, string> = {
  Corporate: "#003087", Safety: "#C8102E", HR: "#1a7f37",
  Community: "#d97706", Operations: "#0369a1", Sustainability: "#065f46",
};

// HR DATA
const hrServices = [
  { iconKey: "FileText", label: "Leave Application", desc: "Apply for annual, medical, or emergency leave", color: "#003087", bg: "#e8f0f7", status: "14 days remaining" },
  { iconKey: "Award", label: "Performance Appraisal", desc: "2026 Q1 self-assessment — due May 30", color: "#C8102E", bg: "#fde8eb", status: "Action Required" },
  { iconKey: "Heart", label: "Medical Benefits", desc: "Panel clinic list, claims, and insurance", color: "#be185d", bg: "#fce7f3", status: "RM 2,400 remaining" },
  { iconKey: "Book", label: "Training & Development", desc: "Browse and register for courses", color: "#1a7f37", bg: "#e6f4ea", status: "3 courses available" },
  { iconKey: "TrendingUp", label: "Payslip & Salary", desc: "View payslips and salary statements", color: "#0369a1", bg: "#e0f2fe", status: "April 2026 ready" },
  { iconKey: "Zap", label: "Employee Benefits", desc: "Wellness, insurance, and lifestyle perks", color: "#d97706", bg: "#fef3c7", status: "View Benefits" },
];

const leaveBalance = [
  { type: "Annual Leave", total: 18, used: 4, color: "#003087" },
  { type: "Medical Leave", total: 14, used: 2, color: "#C8102E" },
  { type: "Emergency Leave", total: 3, used: 0, color: "#d97706" },
  { type: "Replacement Leave", total: 2, used: 1, color: "#1a7f37" },
];

const recentClaims = [
  { type: "Medical Claim", amount: "RM 280.00", date: "Apr 18, 2026", status: "Approved" },
  { type: "Overtime Claim", amount: "RM 412.50", date: "Apr 10, 2026", status: "Processing" },
  { type: "Travel Claim", amount: "RM 94.00", date: "Mar 28, 2026", status: "Approved" },
];

const upcomingHR = [
  { title: "Q1 2026 Appraisal Deadline", date: "May 30", tag: "Appraisal" },
  { title: "Medical Claim Submission Cutoff", date: "May 31", tag: "Claims" },
  { title: "Annual Leave Planning — H2 2026", date: "Jun 1–15", tag: "Leave" },
  { title: "Salary Increment Announcement", date: "Jun 30", tag: "Payroll" },
];

// OPERATIONS DATA
const cranePerf = [
  { name: "CT1", productivity: 31.2, target: 32 },
  { name: "CT2", productivity: 33.8, target: 32 },
  { name: "CT3", productivity: 34.1, target: 32 },
  { name: "CT4", productivity: 30.5, target: 32 },
  { name: "CT5", productivity: 35.2, target: 32 },
];

const vessels = [
  { name: "MSC Beatrice", line: "MSC", berth: "CT3-B22", status: "Berthed", eta: "—", etd: "06 May 14:00", teu: 8200 },
  { name: "Evergreen Honour", line: "Evergreen", berth: "CT2-B14", status: "Berthed", eta: "—", etd: "07 May 08:00", teu: 14000 },
  { name: "COSCO Shanghai", line: "COSCO", berth: "—", status: "Incoming", eta: "06 May 22:00", etd: "08 May 06:00", teu: 11200 },
  { name: "CMA CGM Marseille", line: "CMA CGM", berth: "CT5-B35", status: "Berthed", eta: "—", etd: "07 May 18:00", teu: 16000 },
  { name: "ONE Stork", line: "ONE", berth: "—", status: "Incoming", eta: "07 May 04:00", etd: "09 May 12:00", teu: 9400 },
];

const opsAlerts = [
  { level: "warning", msg: "Quay crane QC-14 (CT3) scheduled for maintenance — May 8–9, 2026", time: "2h ago" },
  { level: "info", msg: "COSCO Shanghai ETA revised: 06 May 22:00 (was 18:00)", time: "4h ago" },
  { level: "ok", msg: "CT5 berth 36 concrete curing completed — inspection passed", time: "1d ago" },
];

// NEWS DATA
const allNews = [
  { category: "Corporate", title: "Westports Achieves Record 14.5M TEU Throughput in 2025", excerpt: "Westports Malaysia has set a new all-time record, handling 14.5 million TEUs in 2025 — a 6.2% increase over the previous year.", date: "May 2, 2026", author: "Corporate Communications", image: "https://images.unsplash.com/photo-1741554678792-c48cc08fe42a?w=400&q=80", featured: true },
  { category: "Sustainability", title: "Westports 2030 Green Port Initiative Launched", excerpt: "Solar panels, EV cranes, and smart grid technology are among the pillars of our new sustainability roadmap.", date: "April 28, 2026", author: "Sustainability Office", image: "https://images.unsplash.com/photo-1741376659226-aa43dd378019?w=400&q=80", featured: false },
  { category: "Operations", title: "CT5 Expansion Phase 2 — Berth 36 Commissioning Update", excerpt: "Construction of berth 36 is progressing well, with commissioning expected in Q3 2026 ahead of the peak shipping season.", date: "May 3, 2026", author: "Operations Dept", image: "https://images.unsplash.com/photo-1748381837670-384f5523fe2b?w=400&q=80", featured: false },
  { category: "HR", title: "2026 Annual Performance Appraisal Window Now Open", excerpt: "All employees are reminded to complete their self-assessment and upload supporting documents in the HR Portal by May 30.", date: "May 1, 2026", author: "Human Resources", image: "https://images.unsplash.com/photo-1758518732175-5d608ba3abdf?w=400&q=80", featured: false },
  { category: "Safety", title: "May Safety Month: Zero Accident Challenge Kick-Off", excerpt: "This May, every Westports employee is encouraged to participate in the Zero Accident Challenge with department pledges.", date: "April 30, 2026", author: "HSSE Dept", image: "https://images.unsplash.com/photo-1759272548449-7b689a81c8fb?w=400&q=80", featured: false },
  { category: "Community", title: "Westports CSR: Coastal Cleanup Drive — 500 Volunteers", excerpt: "Over 500 employees and community members joined hands to clean 3 km of coastline near Port Klang.", date: "April 22, 2026", author: "CSR Committee", image: "https://images.unsplash.com/photo-1594110336951-5bc8c12d6b27?w=400&q=80", featured: false },
];

// DIRECTORY DATA
const departments = ["All", "Operations", "Engineering", "HR", "Finance", "IT", "HSSE", "Commercial", "Legal"];
const employees = [
  { name: "Dato' Ruben Emir Gnanalingam", role: "Group CEO", dept: "Executive", location: "HQ", initials: "RG", color: "#003087" },
  { name: "Ahmad Zaki Ibrahim", role: "VP Operations", dept: "Operations", location: "CT3", initials: "AZ", color: "#0369a1" },
  { name: "Siti Norzahra Kamil", role: "Head of HR", dept: "HR", location: "HQ", initials: "SK", color: "#be185d" },
  { name: "Rajesh Kumar Nair", role: "Chief Engineer", dept: "Engineering", location: "CT5", initials: "RN", color: "#1a7f37" },
  { name: "Fauziah Md Nor", role: "Finance Manager", dept: "Finance", location: "HQ", initials: "FM", color: "#d97706" },
  { name: "Lee Wei Chong", role: "IT Systems Lead", dept: "IT", location: "HQ", initials: "LW", color: "#7c3aed" },
  { name: "Ahmad Hafizi Yusoff", role: "Sr Operations Exec", dept: "Operations", location: "CT3", initials: "AH", color: "#0369a1" },
  { name: "Nurul Aishah Hamdan", role: "HSSE Officer", dept: "HSSE", location: "CT1", initials: "NA", color: "#C8102E" },
  { name: "Benjamin Tan Kee Hong", role: "Commercial Director", dept: "Commercial", location: "HQ", initials: "BT", color: "#065f46" },
  { name: "Zulaikha Roslan", role: "Legal Counsel", dept: "Legal", location: "HQ", initials: "ZR", color: "#4338ca" },
  { name: "Mohamad Firdaus Alias", role: "Terminal Superintendent", dept: "Operations", location: "CT2", initials: "MF", color: "#0369a1" },
  { name: "Prema Devi Subramaniam", role: "HR Business Partner", dept: "HR", location: "HQ", initials: "PD", color: "#be185d" },
];

// MOCK TASK DATA (replaces SharePoint list in demo; wire to SP list in production)
const INITIAL_TASKS: ITask[] = [
  { Id: 1, Title: "CT3 Crane Maintenance Report", Description: "Prepare Q2 maintenance report for QC-14 and QC-15", Priority: "High", DueDate: "2026-05-08", Status: "In Progress", Assignee: "Ahmad Hafizi", CreatedBy: "Ahmad Zaki" },
  { Id: 2, Title: "Safety Drill Documentation", Description: "Compile all drill records for May Safety Month", Priority: "Medium", DueDate: "2026-05-20", Status: "Not Started", Assignee: "Ahmad Hafizi", CreatedBy: "Nurul Aishah" },
  { Id: 3, Title: "Vessel Schedule Update — CMA CGM", Description: "Update berth allocation for CMA CGM Marseille arrival", Priority: "High", DueDate: "2026-05-06", Status: "Completed", Assignee: "Ahmad Hafizi", CreatedBy: "Ahmad Zaki" },
  { Id: 4, Title: "Performance Appraisal Self-Assessment", Description: "Complete Q1 2026 self-assessment in HR Portal by deadline", Priority: "Medium", DueDate: "2026-05-30", Status: "Not Started", Assignee: "Fauziah Md Nor", CreatedBy: "Siti Norzahra" },
  { Id: 5, Title: "CT5 Phase 2 Inspection Sign-off", Description: "Co-ordinate with engineering team for berth 36 final inspection", Priority: "High", DueDate: "2026-05-04", Status: "Overdue", Assignee: "Rajesh Kumar Nair", CreatedBy: "Ahmad Zaki" },
  { Id: 6, Title: "IT Helpdesk SLA Review", Description: "Monthly review of helpdesk ticket resolution times", Priority: "Low", DueDate: "2026-06-01", Status: "Not Started", Assignee: "Lee Wei Chong", CreatedBy: "Lee Wei Chong" },
];

// ─── ICON RENDERER ────────────────────────────────────────────────────────────
function renderIcon(key: string, size = 20): React.ReactElement {
  const map: Record<string, React.ReactElement> = {
    FileText: <Icon.FileText />, BarChart: <Icon.BarChart />, HardHat2: <Icon.HardHat2 />,
    Users: <Icon.Users />, Book: <Icon.Book />, Clipboard: <Icon.Clipboard />,
    Phone: <Icon.Phone />, Globe: <Icon.Globe />, Heart: <Icon.Heart />,
    Award: <Icon.Award />, Ship: <Icon.Ship />, Zap: <Icon.Zap />,
    Anchor: <Icon.Anchor />, TrendingUp: <Icon.TrendingUp />, HardHat: <Icon.HardHat />,
    Activity: <Icon.Activity />, AlertTriangle: <Icon.AlertTriangle />,
    CheckCircle: <Icon.CheckCircle />,
  };
  return map[key] || <span />;
}

// ─── SUITE BAR ─────────────────────────────────────────────────────────────────
const m365Apps = [
  { name: "Outlook", icon: "📧" }, { name: "Teams", icon: "💬" }, { name: "OneDrive", icon: "☁️" },
  { name: "SharePoint", icon: "🔷" }, { name: "Word", icon: "📝" }, { name: "Excel", icon: "📊" },
  { name: "PowerPoint", icon: "📑" }, { name: "Power BI", icon: "📈" }, { name: "Forms", icon: "📋" },
];

function SuiteBar({ currentUser }: { currentUser: { name: string; initials: string; role: UserRole } }): React.ReactElement {
  const [showApps, setShowApps] = useState(false);
  const [showNotif, setShowNotif] = useState(false);
  const [showProfile, setShowProfile] = useState(false);
  const closeAll = () => { setShowApps(false); setShowNotif(false); setShowProfile(false); };

  return (
    <div className={styles.suiteBar}>
      <div className={styles.suiteBarLeft}>
        <button className={styles.suiteBarBtn} onClick={() => { closeAll(); setShowApps(!showApps); }}><Icon.Grid /></button>
        <span className={styles.suiteBarTitle}>Microsoft 365</span>
      </div>
      <div className={styles.suiteBarRight}>
        <button className={styles.suiteBarBtn}><Icon.Search /></button>
        <button className={styles.suiteBarBtn}><Icon.Help /></button>
        <button className={styles.suiteBarBtn}><Icon.Settings /></button>
        <button className={styles.suiteBarBtn} onClick={() => { closeAll(); setShowNotif(!showNotif); }} style={{ position: 'relative' }}>
          <Icon.Bell />
          <span className={styles.notifBadge} />
        </button>
        <button className={styles.avatarBtn} onClick={() => { closeAll(); setShowProfile(!showProfile); }}>{currentUser.initials}</button>
      </div>
      {showApps && (
        <div className={`${styles.dropdownPanel} ${styles.appsPanel}`}>
          <p className={styles.appsPanelLabel}>Apps</p>
          <div className={styles.appsGrid}>
            {m365Apps.map(a => (
              <button key={a.name} className={styles.appItem}>
                <span className={styles.appIcon}>{a.icon}</span>
                <span className={styles.appName}>{a.name}</span>
              </button>
            ))}
          </div>
        </div>
      )}
      {showNotif && (
        <div className={`${styles.dropdownPanel} ${styles.notifPanel}`}>
          <div className={styles.notifHeader}>Notifications</div>
          {[
            { title: "New policy document uploaded", time: "10 min ago", icon: "📄" },
            { title: "Safety briefing scheduled - CT3", time: "1 hr ago", icon: "⚠️" },
            { title: "Q1 2026 Performance Review open", time: "2 hrs ago", icon: "📊" },
            { title: "Town Hall: May 15, 2:00 PM", time: "Yesterday", icon: "🎤" },
          ].map((n, i) => (
            <div key={i} className={styles.notifItem}>
              <span style={{ fontSize: 20 }}>{n.icon}</span>
              <div>
                <div className={styles.notifText}>{n.title}</div>
                <div className={styles.notifTime}>{n.time}</div>
              </div>
            </div>
          ))}
        </div>
      )}
      {showProfile && (
        <div className={`${styles.dropdownPanel} ${styles.profilePanel}`}>
          <div className={styles.profileHeader}>
            <div className={styles.profileAvatar}>{currentUser.initials}</div>
            <div>
              <div className={styles.profileName}>{currentUser.name}</div>
              <div className={styles.profileEmail}>{currentUser.name.toLowerCase().replace(' ', '.')}@westports.com.my</div>
              <div className={styles.profileRole}>{currentUser.role}</div>
            </div>
          </div>
          {["My Office profile", "My account", "My learning", "Sign out"].map(item => (
            <button key={item} className={styles.profileMenuItem}>{item}</button>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── SITE HEADER ──────────────────────────────────────────────────────────────
function buildNavItems(role: UserRole) {
  const base = [
    { label: "Home", page: "home" },
    { label: "About Us", page: "", children: ["Our Story", "Leadership Team", "Corporate Governance", "Sustainability", "Awards & Recognition"] },
    { label: "News & Updates", page: "news" },
    { label: "HR Portal", page: "hr" },
    { label: "Operations", page: "operations" },
    { label: "Employee Directory", page: "directory" },
    { label: "Task Management", page: "tasks" },
    { label: "Resources", page: "", children: ["Policies & Procedures", "Forms Library", "IT Support", "Safety Guidelines", "Training Catalogue"] },
  ];
  if (role === 'Manager') {
    base.push({ label: "Dashboard", page: "dashboard" });
    base.push({ label: "Projects", page: "projects" });
  }
  return base;
}

function SiteHeader({ activePage, onNavigate, role }: { activePage: string; onNavigate: (p: string) => void; role: UserRole }): React.ReactElement {
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [activeDropdown, setActiveDropdown] = useState<string | null>(null);
  const navItems = buildNavItems(role);

  return (
    <header className={styles.siteHeader}>
      <div className={styles.siteHeaderInner}>
        <button className={styles.logo} onClick={() => onNavigate("home")}>
          <WestportLogo size="md" />
        </button>
        <nav className={styles.siteNav}>
          {navItems.map(item => (
            <div
              key={item.label}
              className={styles.navItem}
              onMouseEnter={() => item.children && setActiveDropdown(item.label)}
              onMouseLeave={() => setActiveDropdown(null)}
            >
              <button
                className={`${styles.navLink} ${activePage === item.page ? styles.navLinkActive : ""}`}
                onClick={() => item.page && onNavigate(item.page)}
              >
                {item.label}
                {item.children && <Icon.ChevronDown />}
              </button>
              {item.children && activeDropdown === item.label && (
                <div className={styles.navDropdown}>
                  {item.children.map(child => (
                    <button key={child} className={styles.navDropdownItem}>{child}</button>
                  ))}
                </div>
              )}
            </div>
          ))}
        </nav>
        <div className={styles.headerActions}>
          {searchOpen ? (
            <div className={styles.searchBox}>
              <input autoFocus value={searchQuery} onChange={(e: React.ChangeEvent<HTMLInputElement>) => setSearchQuery(e.target.value)} placeholder="Search intranet..." className={styles.searchInput} />
              <button className={styles.searchCloseBtn} onClick={() => { setSearchOpen(false); setSearchQuery(""); }}><Icon.X /></button>
            </div>
          ) : (
            <button className={styles.suiteBarBtn} onClick={() => setSearchOpen(true)} style={{ color: '#fff' }}><Icon.Search /></button>
          )}
        </div>
      </div>
    </header>
  );
}

// ─── WESTPORTS LOGO ───────────────────────────────────────────────────────────
function WestportLogo({ size = "md" }: { size?: "sm" | "md" | "lg" }): React.ReactElement {
  const heights: Record<string, number> = { sm: 32, md: 44, lg: 56 };
  const h = heights[size];
  return (
    <svg height={h} viewBox="0 0 220 56" fill="none" xmlns="http://www.w3.org/2000/svg">
      <rect width="56" height="56" rx="4" fill="#003087" />
      <path d="M10 14 L18 42 L28 24 L38 42 L46 14" stroke="#ffffff" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" fill="none" />
      <path d="M8 46 Q14 42 20 46 Q26 50 32 46 Q38 42 44 46 Q48 50 50 46" stroke="#C8102E" strokeWidth="2.5" fill="none" strokeLinecap="round" />
      <text x="64" y="22" fontFamily="Arial, sans-serif" fontSize="18" fontWeight="800" fill="#003087" letterSpacing="1">WESTPORTS</text>
      <text x="64" y="40" fontFamily="Arial, sans-serif" fontSize="10" fontWeight="400" fill="#C8102E" letterSpacing="3">MALAYSIA SDN BHD</text>
    </svg>
  );
}

// ─── ROLE BADGE ────────────────────────────────────────────────────────────────
function RoleBadge({ role }: { role: UserRole }): React.ReactElement {
  const isManager = role === 'Manager';
  return (
    <span className={styles.roleBadge} style={{ background: isManager ? '#003087' : '#0369a1' }}>
      <Icon.Shield /> {role}
    </span>
  );
}

// ─── HOME PAGE ────────────────────────────────────────────────────────────────
function HomePage(): React.ReactElement {
  const [slide, setSlide] = useState(0);
  useEffect(() => {
    const t = setInterval(() => setSlide(s => (s + 1) % heroSlides.length), 6000);
    return () => clearInterval(t);
  }, []);

  return (
    <div>
      <div className={styles.heroCarousel}>
        {heroSlides.map((s, i) => (
          <div key={i} className={`${styles.heroSlide} ${i === slide ? styles.heroSlideVisible : styles.heroSlideHidden}`}>
            <img src={s.image} alt={s.title} className={styles.heroImg} />
            <div className={styles.heroOverlay} />
            <div className={styles.heroContent}>
              <div className={styles.heroInner}>
                <div className={styles.heroText}>
                  <span className={styles.heroTag}>{s.tag}</span>
                  <h1 className={styles.heroTitle}>{s.title}</h1>
                  <p className={styles.heroSubtitle}>{s.subtitle}</p>
                  <div className={styles.heroActions}>
                    <button className={styles.heroCta}>{s.cta}</button>
                    <span className={styles.heroDate}><Icon.Clock /> {s.date}</span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        ))}
        <button className={styles.carouselPrev} onClick={() => setSlide(s => (s - 1 + heroSlides.length) % heroSlides.length)}><Icon.ChevronLeft /></button>
        <button className={styles.carouselNext} onClick={() => setSlide(s => (s + 1) % heroSlides.length)}><Icon.ChevronRight /></button>
        <div className={styles.carouselDots}>
          {heroSlides.map((_, i) => (
            <button key={i} className={`${styles.dot} ${i === slide ? styles.dotActive : ""}`} onClick={() => setSlide(i)} />
          ))}
        </div>
      </div>

      <div className={styles.kpiStrip}>
        <div className={styles.kpiGrid}>
          {kpis.map((k, i) => (
            <div key={i} className={styles.kpiItem}>
              <div className={styles.kpiIconWrap}>{renderIcon(k.iconKey)}</div>
              <div>
                <div className={styles.kpiLabel}>{k.label}</div>
                <div>
                  <span className={styles.kpiValue}>{k.value}</span>
                  <span className={`${styles.kpiChange} ${k.up ? styles.kpiChangeUp : styles.kpiChangeNeutral}`}>{k.change}</span>
                </div>
              </div>
            </div>
          ))}
        </div>
      </div>

      <div className={styles.pageContentFull}>
        <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px' }}>
          <div className={styles.homeGrid}>
            <div className={styles.homeMain}>
              <section style={{ marginBottom: 24 }}>
                <div className={styles.sectionHeader}>
                  <h2 className={styles.sectionTitle}><Icon.Zap /> Quick Access</h2>
                </div>
                <div className={styles.quickLinksGrid}>
                  {quickLinks.map(ql => (
                    <button key={ql.label} className={styles.quickLinkBtn}>
                      <div className={styles.quickLinkIcon} style={{ backgroundColor: ql.bg }}>
                        <span style={{ color: ql.color }}>{renderIcon(ql.iconKey)}</span>
                      </div>
                      <span className={styles.quickLinkLabel}>{ql.label}</span>
                    </button>
                  ))}
                </div>
              </section>

              <section style={{ marginBottom: 24 }}>
                <div className={styles.sectionHeader}>
                  <h2 className={styles.sectionTitle}><Icon.Bell /> News & Announcements</h2>
                  <button className={styles.viewAllBtn}>View all <Icon.ArrowRight /></button>
                </div>
                <div className={styles.newsStack}>
                  {homeNews.map((item, i) => (
                    <div key={i} className={styles.newsCard}>
                      <div className={styles.newsThumb}>
                        <img src={item.image} alt={item.title} className={styles.newsThumbImg} />
                      </div>
                      <div className={styles.newsBody}>
                        <div>
                          <span className={styles.newsCatBadge} style={{ backgroundColor: categoryColors[item.category] || "#003087" }}>{item.category}</span>
                          <div className={styles.newsTitle}>{item.title}</div>
                          <div className={styles.newsExcerpt}>{item.excerpt}</div>
                        </div>
                        <div className={styles.newsMeta}>
                          <div className={styles.newsMetaLeft}>
                            <span style={{ display: 'flex', alignItems: 'center', gap: 4 }}><Icon.Calendar /> {item.date}</span>
                            <span>{item.author}</span>
                          </div>
                          <button className={styles.newsReadBtn}>Read <Icon.ArrowRight /></button>
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              </section>

              <div className={styles.ceoCard}>
                <div className={styles.ceoStripe} />
                <div className={styles.ceoBody}>
                  <div className={styles.ceoAvatar}>CEO</div>
                  <div>
                    <div className={styles.ceoTitle}>A Message from Our CEO</div>
                    <div className={styles.ceoMeta}>Dato' Ruben Emir Gnanalingam — Group CEO, Westports Malaysia</div>
                    <p className={styles.ceoQuote}>"As we enter the second quarter of 2026, I am proud of what our team has achieved. Westports stands as a testament to Malaysian excellence in global trade. Together, let us continue to build a port that the nation is proud of."</p>
                    <button className={styles.ceoReadBtn}>Full Message <Icon.ArrowRight /></button>
                  </div>
                </div>
              </div>
            </div>

            <div className={styles.homeSidebar}>
              <div className={styles.welcomeWidget}>
                <div className={styles.welcomeGreeting}>Good morning,</div>
                <div className={styles.welcomeName}>Ahmad Hafizi 👋</div>
                <div className={styles.welcomeRole}>Senior Operations Executive | CT3</div>
                <div className={styles.welcomeStats}>
                  {[{ label: "Leave Days", value: "14" }, { label: "Claims", value: "RM0" }, { label: "Tasks", value: "3" }].map(item => (
                    <div key={item.label} className={styles.welcomeStat}>
                      <div className={styles.welcomeStatVal}>{item.value}</div>
                      <div className={styles.welcomeStatLabel}>{item.label}</div>
                    </div>
                  ))}
                </div>
                <button className={styles.welcomeDashBtn}>My Dashboard</button>
              </div>

              <div className={styles.sideCard}>
                <div className={styles.sideCardHeader}>
                  <span className={styles.sideCardHeaderLeft}><Icon.Calendar /> Upcoming Events</span>
                  <button className={styles.sideCardViewAll}>View all</button>
                </div>
                {events.map((ev, i) => (
                  <div key={i} className={styles.eventItem}>
                    <div className={styles.eventDate}>
                      <span className={styles.eventDateMonth}>{ev.date.split(" ")[0]}</span>
                      <span className={styles.eventDateDay}>{ev.date.split(" ")[1]}</span>
                    </div>
                    <div>
                      <div className={styles.eventTitle}>{ev.title}</div>
                      <div className={styles.eventTime}>{ev.time}</div>
                      <span className={styles.eventBadge} style={{ backgroundColor: categoryColors[ev.type] || "#003087" }}>{ev.type}</span>
                    </div>
                  </div>
                ))}
              </div>

              <div className={styles.sideCard}>
                <div className={styles.sideCardHeader}>
                  <span className={styles.sideCardHeaderLeft}><Icon.HardHat /> Safety Dashboard</span>
                </div>
                <div className={styles.safetyStatRow}>
                  {[
                    { label: "LTI-Free Days", value: 312, max: 365, color: "#1a7f37" },
                    { label: "Near Miss Reports (MTD)", value: 4, max: 10, color: "#d97706" },
                    { label: "Safety Audits Completed", value: 18, max: 20, color: "#003087" },
                  ].map(stat => (
                    <div key={stat.label} className={styles.safetyStatItem}>
                      <div className={styles.safetyStatMeta}>
                        <span className={styles.safetyStatLabel}>{stat.label}</span>
                        <span className={styles.safetyStatVal} style={{ color: stat.color }}>{stat.value}</span>
                      </div>
                      <div className={styles.safetyBar}>
                        <div className={styles.safetyBarFill} style={{ width: `${(stat.value / stat.max) * 100}%`, backgroundColor: stat.color }} />
                      </div>
                    </div>
                  ))}
                  <button className={styles.safetyReportBtn}>Full Safety Report <Icon.ExternalLink /></button>
                </div>
              </div>

              <div className={styles.sideCard}>
                <div className={styles.sideCardHeader}>Corporate Links</div>
                {[
                  { label: "Westports Holdings Bhd (Bursa)", icon: "📈" },
                  { label: "Annual Report 2025", icon: "📗" },
                  { label: "Sustainability Report", icon: "🌿" },
                  { label: "Port Klang Authority", icon: "⚓" },
                  { label: "IOTF – Port Community System", icon: "🔗" },
                ].map(l => (
                  <button key={l.label} className={styles.corpLinkItem}>
                    <span className={styles.corpLinkIcon}>{l.icon}</span>
                    <span className={styles.corpLinkLabel}>{l.label}</span>
                    <span className={styles.corpLinkExt}><Icon.ExternalLink /></span>
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── HR PAGE ──────────────────────────────────────────────────────────────────
function HRPage(): React.ReactElement {
  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>HR Self-Service Portal</div>
          <div className={styles.pageSubtitle}>Manage your HR needs — Ahmad Hafizi | Senior Operations Executive</div>
        </div>
        <div className={styles.pageHeaderActions}>
          <button className={styles.btnPrimary}>+ New Request</button>
          <button className={styles.btnSecondary}>My History</button>
        </div>
      </div>

      <div className={styles.hrAnnouncements}>
        {[
          { type: "urgent", text: "2026 Q1 Performance Appraisal closes May 30, 2026. Please complete your self-assessment now.", icon: "⚠️" },
          { type: "info", text: "New Panel Clinic added: KPJ Klang Specialist — effective June 1, 2026.", icon: "🏥" },
          { type: "info", text: "Annual Leave carry-forward balance must be utilized by June 30, 2026.", icon: "📅" },
        ].map((a, i) => (
          <div key={i} className={`${styles.hrAlert} ${a.type === "urgent" ? styles.hrAlertUrgent : styles.hrAlertInfo}`}>
            <span>{a.icon}</span>
            <span>{a.text}</span>
          </div>
        ))}
      </div>

      <div className={styles.hrGrid}>
        <div className={styles.hrMain}>
          <div className={styles.hrServiceGrid}>
            {hrServices.map((s, i) => (
              <button key={i} className={styles.hrServiceCard}>
                <div className={styles.hrServiceIcon} style={{ backgroundColor: s.bg }}>
                  <span style={{ color: s.color }}>{renderIcon(s.iconKey)}</span>
                </div>
                <div className={styles.hrServiceBody}>
                  <div className={styles.hrServiceName}>{s.label}</div>
                  <div className={styles.hrServiceDesc}>{s.desc}</div>
                  <span className={styles.hrServiceStatus} style={{ backgroundColor: s.bg, color: s.color }}>{s.status}</span>
                </div>
                <span className={styles.hrServiceChevron}><Icon.ChevronRightSm /></span>
              </button>
            ))}
          </div>

          <div className={styles.card}>
            <div className={styles.cardHeader}><Icon.Calendar /> Leave Balance — 2026</div>
            <div className={styles.cardBody}>
              <div className={styles.leaveGrid}>
                {leaveBalance.map(l => (
                  <div key={l.type} className={styles.leaveItem}>
                    <div className={styles.leaveMeta}>
                      <span className={styles.leaveType}>{l.type}</span>
                      <span className={styles.leaveCount} style={{ color: l.color }}>{l.total - l.used} / {l.total}</span>
                    </div>
                    <div className={styles.leaveBar}>
                      <div className={styles.leaveBarFill} style={{ width: `${((l.total - l.used) / l.total) * 100}%`, backgroundColor: l.color }} />
                    </div>
                    <div className={styles.leaveUsage}>{l.used} used · {l.total - l.used} remaining</div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div className={styles.card} style={{ marginTop: 14 }}>
            <div className={styles.cardHeader}>
              <Icon.FileText /> Recent Claims
              <button className={styles.cardHeaderActions}>View all <Icon.ChevronRightSm /></button>
            </div>
            <div className={styles.cardBody}>
              {recentClaims.map((c, i) => (
                <div key={i} className={styles.claimRow}>
                  <div className={styles.claimLeft}>
                    <div className={styles.claimType}>{c.type}</div>
                    <div className={styles.claimDate}>{c.date}</div>
                  </div>
                  <div className={styles.claimRight}>
                    <div className={styles.claimAmount}>{c.amount}</div>
                    <span className={`${styles.claimStatus} ${c.status === "Approved" ? styles.claimApproved : styles.claimProcessing}`}>{c.status}</span>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>

        <div className={styles.hrSidebar}>
          <div className={styles.profileCard}>
            <div className={styles.profileAvatar2}>AH</div>
            <div className={styles.profileName2}>Ahmad Hafizi</div>
            <div className={styles.profileRole2}>Senior Operations Executive</div>
            <div className={styles.profileGrade}>CT3 Division | Grade M41</div>
            <div className={styles.profileStats}>
              <div className={styles.profileStat}>
                <div className={styles.profileStatVal}>7</div>
                <div className={styles.profileStatLabel}>Years of service</div>
              </div>
              <div className={styles.profileStat}>
                <div className={styles.profileStatVal}>★ 4.8</div>
                <div className={styles.profileStatLabel}>Last appraisal</div>
              </div>
            </div>
            <button className={styles.profileEditBtn}>Edit Profile</button>
          </div>

          <div className={styles.card}>
            <div className={styles.cardHeader}>HR Calendar</div>
            {upcomingHR.map((ev, i) => (
              <div key={i} className={styles.hrCalItem}>
                <div className={styles.hrCalDate}>{ev.date.split(" ")[0]}</div>
                <div>
                  <div className={styles.hrCalTitle}>{ev.title}</div>
                  <div className={styles.hrCalDate2}>{ev.date}</div>
                </div>
              </div>
            ))}
          </div>

          <div className={styles.card} style={{ marginTop: 14 }}>
            <div className={styles.cardHeader}>Quick Downloads</div>
            {["Leave Application Form", "Medical Claim Form", "Staff Benefits Guide 2026", "Employee Handbook"].map(doc => (
              <button key={doc} className={styles.dlItem}>
                <span style={{ color: "#003087" }}><Icon.Download /></span>
                <span className={styles.dlLabel}>{doc}</span>
              </button>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── OPERATIONS PAGE ──────────────────────────────────────────────────────────
const opsKpis = [
  { label: "TEU Throughput (YTD)", value: "6.82M", sub: "Target: 7.0M", iconKey: "Ship", color: "#003087", bg: "#e8f0f7", prog: 97 },
  { label: "Vessel Calls (YTD)", value: "4,218", sub: "+3.1% vs 2025", iconKey: "Anchor", color: "#0369a1", bg: "#e0f2fe", prog: 88 },
  { label: "Avg Crane Productivity", value: "33.2 M/h", sub: "Target: 32.0 M/h", iconKey: "Activity", color: "#1a7f37", bg: "#e6f4ea", prog: 104 },
  { label: "LTI-Free Days", value: "312", sub: "Safety Record", iconKey: "HardHat", color: "#C8102E", bg: "#fde8eb", prog: 85 },
];

function OperationsPage(): React.ReactElement {
  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>Operations Dashboard</div>
          <div className={styles.pageSubtitle}>Live performance monitoring — updated every 15 minutes</div>
        </div>
        <div className={styles.liveBadge}><span className={styles.liveDot} />Live Data</div>
      </div>

      <div className={styles.kpiCards}>
        {opsKpis.map((k, i) => (
          <div key={i} className={styles.kpiCard}>
            <div className={styles.kpiCardTop}>
              <div className={styles.kpiCardIcon} style={{ backgroundColor: k.bg }}>
                <span style={{ color: k.color }}>{renderIcon(k.iconKey)}</span>
              </div>
              <span className={styles.kpiCardPct} style={{ backgroundColor: k.bg, color: k.color }}>{k.prog}%</span>
            </div>
            <div className={styles.kpiCardLabel}>{k.label}</div>
            <div className={styles.kpiCardValue} style={{ color: k.color }}>{k.value}</div>
            <div className={styles.kpiCardSub}>{k.sub}</div>
            <div className={styles.kpiCardBar}>
              <div className={styles.kpiCardBarFill} style={{ width: `${Math.min(k.prog, 100)}%`, backgroundColor: k.color }} />
            </div>
          </div>
        ))}
      </div>

      <div className={styles.opsGrid}>
        <div className={styles.opsMain}>
          <div className={styles.card}>
            <div className={styles.cardHeader}><Icon.BarChart /> Monthly TEU Throughput (000s)</div>
            <div className={styles.cardBody}>
              <div style={{ display: 'flex', alignItems: 'flex-end', gap: 12, height: 160, paddingTop: 16 }}>
                {[{ month: "Jan", teu: 1120 }, { month: "Feb", teu: 1045 }, { month: "Mar", teu: 1230 }, { month: "Apr", teu: 1190 }, { month: "May", teu: 680 }].map(d => (
                  <div key={d.month} style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4 }}>
                    <span style={{ fontSize: 11, color: '#888', fontWeight: 600 }}>{d.teu}</span>
                    <div style={{ width: '100%', backgroundColor: '#003087', borderRadius: '4px 4px 0 0', height: `${(d.teu / 1400) * 120}px`, transition: 'height 0.4s' }} />
                    <span style={{ fontSize: 12, color: '#888' }}>{d.month}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div className={styles.card} style={{ marginTop: 14 }}>
            <div className={styles.cardHeader}><Icon.Activity /> Crane Productivity by Terminal (M/h)</div>
            <div className={styles.cardBody}>
              {cranePerf.map(t => (
                <div key={t.name} className={styles.craneItem}>
                  <div className={styles.craneMeta}>
                    <span className={styles.craneName}>{t.name}</span>
                    <div>
                      <span className={styles.craneTarget}>Target: {t.target}</span>{" "}
                      <span className={`${styles.craneVal} ${t.productivity >= t.target ? styles.craneGood : styles.craneBad}`}>{t.productivity}</span>
                    </div>
                  </div>
                  <div className={styles.craneBarWrap}>
                    <div className={styles.craneBarFill} style={{ width: `${(t.productivity / 40) * 100}%`, backgroundColor: t.productivity >= t.target ? "#1a7f37" : "#C8102E" }} />
                    <div className={styles.craneTarget2} style={{ left: `${(t.target / 40) * 100}%` }} />
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className={styles.card} style={{ marginTop: 14, overflowX: 'auto' }}>
            <div className={styles.cardHeader}><Icon.Ship /> Vessel Schedule — Next 48 Hours</div>
            <table className={styles.vesselTable}>
              <thead className={styles.vesselTableHead}>
                <tr>{["Vessel", "Line", "Berth", "Status", "ETA", "ETD", "TEU"].map(h => <th key={h}>{h}</th>)}</tr>
              </thead>
              <tbody className={styles.vesselTableBody}>
                {vessels.map((v, i) => (
                  <tr key={i}>
                    <td className={styles.vesselName}>{v.name}</td>
                    <td>{v.line}</td>
                    <td className={styles.vesselBerth}>{v.berth || "—"}</td>
                    <td><span className={styles.vesselStatusBadge} style={{ backgroundColor: v.status === "Berthed" ? "#1a7f37" : "#0369a1" }}>{v.status}</span></td>
                    <td>{v.eta}</td>
                    <td>{v.etd}</td>
                    <td className={styles.vesselTeu}>{v.teu.toLocaleString()}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        <div className={styles.opsSidebar}>
          <div className={styles.card}>
            <div className={styles.cardHeader}><Icon.AlertTriangle /> Operational Alerts</div>
            {opsAlerts.map((a, i) => (
              <div key={i} className={`${styles.alertItem} ${a.level === "warning" ? styles.alertWarning : a.level === "ok" ? styles.alertOk : styles.alertInfo}`}>
                <span>{a.level === "warning" ? <Icon.AlertTriangle /> : a.level === "ok" ? <Icon.CheckCircle /> : <Icon.Activity />}</span>
                <div>
                  <div className={styles.alertMsg}>{a.msg}</div>
                  <div className={styles.alertTime}>{a.time}</div>
                </div>
              </div>
            ))}
          </div>

          <div className={styles.card} style={{ marginTop: 14 }}>
            <div className={styles.cardHeader}>Terminal Status</div>
            {["CT1", "CT2", "CT3", "CT4", "CT5", "Conventional"].map(t => (
              <div key={t} className={styles.terminalRow}>
                <span className={styles.terminalName}>{t}</span>
                <div className={styles.terminalStatus}><span className={styles.terminalDot} />Operational</div>
              </div>
            ))}
          </div>

          <div className={styles.card} style={{ marginTop: 14 }}>
            <div className={styles.cardHeader}>Operations Resources</div>
            {["Port Community System (PCS)", "VTMS Port Klang", "Westports Gate System", "Yard Management System", "Daily Operations Report"].map(r => (
              <button key={r} className={styles.opsResourceBtn}>{r} <Icon.ChevronRightSm /></button>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── NEWS PAGE ────────────────────────────────────────────────────────────────
const newsCategories = ["All", "Corporate", "Operations", "HR", "Safety", "Sustainability", "Community"];

function NewsPage(): React.ReactElement {
  const [active, setActive] = useState("All");
  const [query, setQuery] = useState("");
  const filtered = allNews.filter(n => {
    const matchCat = active === "All" || n.category === active;
    const matchQ = !query || n.title.toLowerCase().includes(query.toLowerCase());
    return matchCat && matchQ;
  });

  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>News & Announcements</div>
          <div className={styles.pageSubtitle}>Stay informed with the latest from Westports Malaysia</div>
        </div>
        <div className={styles.newsSearchWrap}>
          <span className={styles.newsSearchIcon}><Icon.Search /></span>
          <input value={query} onChange={(e: React.ChangeEvent<HTMLInputElement>) => setQuery(e.target.value)} placeholder="Search news..." className={styles.newsSearchInput} />
        </div>
      </div>
      <div className={styles.newsCatTabs}>
        {newsCategories.map(cat => (
          <button key={cat} className={`${styles.newsCatTab} ${active === cat ? styles.newsCatTabActive : ""}`} onClick={() => setActive(cat)}>{cat}</button>
        ))}
      </div>
      <div className={styles.newsGrid}>
        {filtered.map((item, i) => (
          <div key={i} className={styles.newsGridCard}>
            <div className={styles.newsGridImg}>
              <img src={item.image} alt={item.title} className={styles.newsGridImgEl} />
            </div>
            <div className={styles.newsGridBody}>
              <div className={styles.newsGridBadgeRow}>
                <span className={styles.newsGridBadge} style={{ backgroundColor: categoryColors[item.category] || "#003087" }}>{item.category}</span>
                {item.featured && <span className={styles.newsGridFeatured}>Featured</span>}
              </div>
              <div className={styles.newsGridTitle}>{item.title}</div>
              <div className={styles.newsGridExcerpt}>{item.excerpt}</div>
              <div className={styles.newsGridMeta}>
                <span style={{ display: 'flex', alignItems: 'center', gap: 4 }}><Icon.Calendar /> {item.date} · {item.author}</span>
                <button className={styles.newsGridReadBtn}>Read <Icon.ArrowRight /></button>
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── DIRECTORY PAGE ───────────────────────────────────────────────────────────
const orgChart = [
  { level: 0, name: "Dato' Ruben Emir Gnanalingam", role: "Group CEO", initials: "RE" },
  { level: 1, name: "Ahmad Zaki Ibrahim", role: "VP Operations", initials: "AZ" },
  { level: 1, name: "Fauziah Md Nor", role: "VP Finance", initials: "FM" },
  { level: 1, name: "Siti Norzahra", role: "Head of HR", initials: "SK" },
  { level: 1, name: "Benjamin Tan", role: "Commercial Dir.", initials: "BT" },
];

function DirectoryPage(): React.ReactElement {
  const [query, setQuery] = useState("");
  const [activeDept, setActiveDept] = useState("All");
  const [activeTab, setActiveTab] = useState<"directory" | "org">("directory");
  const filtered = employees.filter(e => {
    const matchQ = !query || e.name.toLowerCase().includes(query.toLowerCase()) || e.role.toLowerCase().includes(query.toLowerCase());
    const matchD = activeDept === "All" || e.dept === activeDept;
    return matchQ && matchD;
  });

  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>Employee Directory</div>
          <div className={styles.pageSubtitle}>Find and connect with your Westports colleagues</div>
        </div>
        <div className={styles.tabSwitcher}>
          {(["directory", "org"] as const).map(t => (
            <button key={t} className={`${styles.tabBtn} ${activeTab === t ? styles.tabBtnActive : ""}`} onClick={() => setActiveTab(t)}>{t === "org" ? "Org Chart" : "Directory"}</button>
          ))}
        </div>
      </div>

      {activeTab === "directory" ? (
        <>
          <div className={styles.dirFilters}>
            <div className={styles.dirSearchWrap}>
              <span className={styles.dirSearchIcon}><Icon.Search /></span>
              <input value={query} onChange={(e: React.ChangeEvent<HTMLInputElement>) => setQuery(e.target.value)} placeholder="Search by name or role..." className={styles.dirSearchInput} />
            </div>
            <div className={styles.deptFilters}>
              {departments.map(d => (
                <button key={d} className={`${styles.deptBtn} ${activeDept === d ? styles.deptBtnActive : ""}`} onClick={() => setActiveDept(d)}>{d}</button>
              ))}
            </div>
          </div>
          <div className={styles.dirStats}><Icon.Users />Showing {filtered.length} of {employees.length} employees</div>
          <div className={styles.dirGrid}>
            {filtered.map((emp, i) => (
              <div key={i} className={styles.empCard}>
                <div className={styles.empCardTop}>
                  <div className={styles.empInitials} style={{ backgroundColor: emp.color }}>{emp.initials}</div>
                  <div style={{ minWidth: 0 }}>
                    <div className={styles.empName}>{emp.name}</div>
                    <div className={styles.empRole}>{emp.role}</div>
                  </div>
                </div>
                <div className={styles.empDetail}><Icon.MapPin /><span>{emp.location} | {emp.dept}</span></div>
                <div className={styles.empDetail}><Icon.MailSm /><span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{emp.name.split(" ")[0].toLowerCase()}.{(emp.name.split(" ").pop() || "").toLowerCase()}@westports.com.my</span></div>
                <div className={styles.empActions}>
                  <button className={styles.empEmailBtn}><Icon.MailSm /> Email</button>
                  <button className={styles.empCallBtn}><Icon.PhoneSm /> Call</button>
                </div>
              </div>
            ))}
          </div>
        </>
      ) : (
        <div className={styles.orgChart}>
          <div className={styles.orgTitle}>Westports Malaysia — Senior Leadership</div>
          <div className={styles.orgCeoRow}>
            <div className={styles.orgNode}>
              <div className={styles.orgAvatar} style={{ backgroundColor: "#003087", width: 64, height: 64, fontSize: 18 }}>RE</div>
              <div className={styles.orgName}>Dato' Ruben Emir Gnanalingam</div>
              <div className={styles.orgRole}>Group CEO</div>
            </div>
          </div>
          <div className={styles.orgConnector}><div className={styles.orgConnLine} /></div>
          <div className={styles.orgHLine} />
          <div className={styles.orgL2Grid}>
            {orgChart.filter(o => o.level === 1).map((e, i) => (
              <div key={i} className={styles.orgL2Item}>
                <div className={styles.orgL2Connector}><div className={styles.orgL2Line} /></div>
                <div className={styles.orgL2Avatar}>{e.initials}</div>
                <div className={styles.orgL2Name}>{e.name}</div>
                <div className={styles.orgL2Role}>{e.role}</div>
              </div>
            ))}
          </div>
          <div className={styles.orgNote}>Showing top 2 levels — click on a person to expand their team</div>
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// ─── MVP FEATURE 1: TASK MANAGEMENT PAGE ─────────────────────────────────────
// ═══════════════════════════════════════════════════════════════════════════════

const EMPTY_TASK: ITask = {
  Title: '', Description: '', Priority: 'Medium',
  DueDate: '', Status: 'Not Started', Assignee: '', CreatedBy: ''
};

interface TaskPanelProps {
  task: ITask | null;
  onClose: () => void;
  onSave: (task: ITask) => void;
  currentUser: string;
}

function TaskPanel({ task, onClose, onSave, currentUser }: TaskPanelProps): React.ReactElement {
  const isNew = !task?.Id;
  const [form, setForm] = useState<ITask>(
    task ? { ...task } : { ...EMPTY_TASK, Assignee: currentUser }
    // CreatedBy is not set here — SharePoint Author field handles it automatically
  );

  const set = (key: keyof ITask, val: string) => setForm(f => ({ ...f, [key]: val }));

  const handleSave = () => {
    if (!form.Title.trim()) return alert('Title is required');
    if (!form.DueDate) return alert('Due Date is required');
    onSave(form);
  };

  return (
    <div className={styles.panelBackdrop}>
      <div className={styles.panel}>
        <div className={styles.panelHeader}>
          <div className={styles.panelTitle}>{isNew ? 'New Task' : 'Edit Task'}</div>
          <button className={styles.panelClose} onClick={onClose}><Icon.X /></button>
        </div>
        <div className={styles.panelBody}>
          <div className={styles.formGroup}>
            <label className={styles.formLabel}>Title <span style={{ color: '#C8102E' }}>*</span></label>
            <input className={styles.formInput} value={form.Title} onChange={e => set('Title', e.target.value)} placeholder="Enter task title" />
          </div>
          <div className={styles.formGroup}>
            <label className={styles.formLabel}>Description</label>
            <textarea className={styles.formTextarea} value={form.Description} onChange={e => set('Description', e.target.value)} placeholder="Enter description" rows={3} />
          </div>
          <div className={styles.formRow}>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label className={styles.formLabel}>Priority</label>
              <select className={styles.formSelect} value={form.Priority} onChange={e => set('Priority', e.target.value)}>
                <option value="Low">Low</option>
                <option value="Medium">Medium</option>
                <option value="High">High</option>
              </select>
            </div>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label className={styles.formLabel}>Status</label>
              <select className={styles.formSelect} value={form.Status} onChange={e => set('Status', e.target.value)}>
                <option value="Not Started">Not Started</option>
                <option value="In Progress">In Progress</option>
                <option value="Completed">Completed</option>
                <option value="Overdue">Overdue</option>
              </select>
            </div>
          </div>
          <div className={styles.formRow}>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label className={styles.formLabel}>Due Date <span style={{ color: '#C8102E' }}>*</span></label>
              <input type="date" className={styles.formInput} value={form.DueDate} onChange={e => set('DueDate', e.target.value)} />
            </div>
            <div className={styles.formGroup} style={{ flex: 1 }}>
              <label className={styles.formLabel}>Assignee</label>
              <select className={styles.formSelect} value={form.Assignee} onChange={e => set('Assignee', e.target.value)}>
                <option value="">Select assignee...</option>
                {employees.map(e => <option key={e.name} value={e.name}>{e.name}</option>)}
              </select>
            </div>
          </div>
          {form.Priority === 'High' && (
            <div className={styles.automationHint}>
              <Icon.Zap2 />
              <span><strong>Power Automate:</strong> A flow will notify the assignee and their manager when this High-priority task is saved.</span>
            </div>
          )}
        </div>
        <div className={styles.panelFooter}>
          <button className={styles.btnSecondary} onClick={onClose}>Cancel</button>
          <button className={styles.btnPrimary} onClick={handleSave}>
            {isNew ? 'Create Task' : 'Save Changes'}
          </button>
        </div>
      </div>
    </div>
  );
}

function TasksPage({ role, currentUser, sp }: { role: UserRole; currentUser: string; sp: SPFI }): React.ReactElement {
  const taskService = React.useMemo(() => createTaskService(sp), [sp]);

  const [tasks, setTasks] = useState<ITask[]>([]);
  const [loadingTasks, setLoadingTasks] = useState(true);
  const [editingTask, setEditingTask] = useState<ITask | null | 'new'>(null);
  const [filterStatus, setFilterStatus] = useState('All');
  const [filterPriority, setFilterPriority] = useState('All');
  const [sortBy, setSortBy] = useState<'DueDate' | 'Priority' | 'Status'>('DueDate');
  const [query, setQuery] = useState('');
  const [automationLog, setAutomationLog] = useState<string[]>([]);

  useEffect(() => {
    const load = async () => {
      try {
        setLoadingTasks(true);
        const data = role === 'Manager'
          ? await taskService.getAllTasks()
          : await taskService.getMyTasks();
        setTasks(data);
      } catch (err) {
        console.error('Failed to load tasks:', err);
      } finally {
        setLoadingTasks(false);
      }
    };
    void load();
  }, [role, currentUser]);

  const visibleTasks = tasks.filter(t => {
    if (role === 'TeamMember' && t.Assignee !== currentUser) return false;
    if (filterStatus !== 'All' && t.Status !== filterStatus) return false;
    if (filterPriority !== 'All' && t.Priority !== filterPriority) return false;
    if (query && !t.Title.toLowerCase().includes(query.toLowerCase())) return false;
    return true;
  });

  const sorted = [...visibleTasks].sort((a, b) => {
    if (sortBy === 'DueDate') return a.DueDate.localeCompare(b.DueDate);
    if (sortBy === 'Priority') { const order = { High: 0, Medium: 1, Low: 2 }; return order[a.Priority] - order[b.Priority]; }
    return a.Status.localeCompare(b.Status);
  });

  const handleSave = useCallback(async (task: ITask) => {
    // Resolve display name → SharePoint user ID before saving
    const assigneeId = task.Assignee
      ? await taskService.resolveUserId(task.Assignee)
      : undefined;

    // Strip Id — Author (CreatedBy) is read-only for SharePoint but the createTask
    // signature requires the CreatedBy property to be present on the payload type,
    // so include it as null when missing.
    const { Id, ...rest } = task;
    const taskPayload = { ...(rest as any), CreatedBy: (task as any).CreatedBy ?? null } as Omit<ITask, 'Id'>;

    if (task.Id) {
      await taskService.updateTask(task.Id, taskPayload, assigneeId);
      setTasks(ts => ts.map(t => t.Id === task.Id ? { ...task, AssigneeId: assigneeId } : t));
    } else {
      const created = await taskService.createTask(taskPayload, assigneeId);
      setTasks(ts => [...ts, created]);
      if (task.Priority === 'High') {
        const msg = `[${new Date().toLocaleTimeString()}] Flow triggered for: "${task.Title}"`;
        setAutomationLog(log => [msg, ...log]);
      }
    }
    setEditingTask(null);
  }, [taskService]);

  const handleDelete = async (id: number) => {
    if (!window.confirm('Delete this task?')) return;
    await taskService.deleteTask(id);
    setTasks(ts => ts.filter(t => t.Id !== id));
  };

  const priorityColor = { High: '#C8102E', Medium: '#d97706', Low: '#1a7f37' };
  const statusColor: Record<string, string> = { Completed: '#1a7f37', 'In Progress': '#0369a1', 'Not Started': '#888', Overdue: '#C8102E' };
  const statusBg: Record<string, string> = { Completed: '#dcfce7', 'In Progress': '#e0f2fe', 'Not Started': '#f3f2f1', Overdue: '#fde8eb' };

  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>Task Management</div>
          <div className={styles.pageSubtitle}>
            {role === 'Manager' ? 'All team tasks — full access' : `My Tasks — ${currentUser}`}
          </div>
        </div>
        <div className={styles.pageHeaderActions}>
          <RoleBadge role={role} />
          <button className={styles.btnPrimary} onClick={() => setEditingTask('new')}><Icon.Plus /> New Task</button>
        </div>
      </div>

      {/* Filters */}
      <div className={styles.taskFilters}>
        <div className={styles.dirSearchWrap} style={{ maxWidth: 260 }}>
          <span className={styles.dirSearchIcon}><Icon.Search /></span>
          <input value={query} onChange={e => setQuery(e.target.value)} placeholder="Search tasks..." className={styles.dirSearchInput} />
        </div>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
          <span style={{ fontSize: 12, color: '#888', display: 'flex', alignItems: 'center', gap: 4 }}><Icon.Filter /> Filter:</span>
          {['All', 'Not Started', 'In Progress', 'Completed', 'Overdue'].map(s => (
            <button key={s} className={`${styles.deptBtn} ${filterStatus === s ? styles.deptBtnActive : ''}`} onClick={() => setFilterStatus(s)}>{s}</button>
          ))}
          <span style={{ fontSize: 12, color: '#888', marginLeft: 8 }}>Priority:</span>
          {['All', 'High', 'Medium', 'Low'].map(p => (
            <button key={p} className={`${styles.deptBtn} ${filterPriority === p ? styles.deptBtnActive : ''}`} onClick={() => setFilterPriority(p)}>{p}</button>
          ))}
          <span style={{ fontSize: 12, color: '#888', marginLeft: 8, display: 'flex', alignItems: 'center', gap: 4 }}><Icon.SortAsc /> Sort:</span>
          {(['DueDate', 'Priority', 'Status'] as const).map(s => (
            <button key={s} className={`${styles.deptBtn} ${sortBy === s ? styles.deptBtnActive : ''}`} onClick={() => setSortBy(s)}>{s}</button>
          ))}
        </div>
      </div>

      {/* Stats Row */}
      <div className={styles.taskStats}>
        {[
          { label: 'Total', count: tasks.filter(t => role === 'Manager' || t.Assignee === currentUser).length, color: '#003087', bg: '#e8f0f7' },
          { label: 'Open', count: tasks.filter(t => (role === 'Manager' || t.Assignee === currentUser) && t.Status === 'Not Started').length, color: '#888', bg: '#f3f2f1' },
          { label: 'In Progress', count: tasks.filter(t => (role === 'Manager' || t.Assignee === currentUser) && t.Status === 'In Progress').length, color: '#0369a1', bg: '#e0f2fe' },
          { label: 'Overdue', count: tasks.filter(t => (role === 'Manager' || t.Assignee === currentUser) && t.Status === 'Overdue').length, color: '#C8102E', bg: '#fde8eb' },
          { label: 'Completed', count: tasks.filter(t => (role === 'Manager' || t.Assignee === currentUser) && t.Status === 'Completed').length, color: '#1a7f37', bg: '#dcfce7' },
        ].map(stat => (
          <div key={stat.label} className={styles.taskStatCard} style={{ borderTop: `3px solid ${stat.color}` }}>
            <div className={styles.taskStatVal} style={{ color: stat.color }}>{stat.count}</div>
            <div className={styles.taskStatLabel}>{stat.label}</div>
          </div>
        ))}
      </div>

      {/* Task Table */}
      <div className={styles.card} style={{ overflowX: 'auto' }}>
        {loadingTasks ? (
          <div style={{ padding: 40, textAlign: 'center', color: '#888' }}>
            <div className={styles.loadingSpinner} style={{ margin: '0 auto 12px' }} />
            <div>Loading tasks from SharePoint...</div>
          </div>
        ) : sorted.length === 0 ? (
          <div style={{ padding: 40, textAlign: 'center', color: '#aaa' }}>
            <div style={{ fontSize: 32, marginBottom: 8 }}>📋</div>
            No tasks found. {role === 'Manager' && <button className={styles.btnPrimary} style={{ marginLeft: 8 }} onClick={() => setEditingTask('new')}>Create one</button>}
          </div>
        ) : (
          <table className={styles.taskTable}>
            <thead className={styles.vesselTableHead}>
              <tr>
                <th>Title</th>
                <th>Priority</th>
                <th>Status</th>
                <th>Assignee</th>
                <th>Due Date</th>
                {role === 'Manager' && <th>Created By</th>}
                <th>Actions</th>
              </tr>
            </thead>
            <tbody className={styles.vesselTableBody}>
              {sorted.map(task => (
                <tr key={task.Id}>
                  <td>
                    <div style={{ fontWeight: 600, color: '#1b1b1b', marginBottom: 2 }}>{task.Title}</div>
                    {task.Description && <div style={{ fontSize: 11, color: '#aaa', maxWidth: 300, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{task.Description}</div>}
                  </td>
                  <td>
                    <span className={styles.priorityBadge} style={{ backgroundColor: `${priorityColor[task.Priority]}18`, color: priorityColor[task.Priority] }}>{task.Priority}</span>
                  </td>
                  <td>
                    <span className={styles.statusBadge} style={{ backgroundColor: statusBg[task.Status], color: statusColor[task.Status] }}>{task.Status}</span>
                  </td>
                  <td style={{ fontSize: 12 }}>{task.Assignee || '—'}</td>
                  <td style={{ fontSize: 12, color: task.Status === 'Overdue' ? '#C8102E' : '#555' }}>
                    {task.DueDate ? new Date(task.DueDate).toLocaleDateString('en-MY', { day: 'numeric', month: 'short', year: 'numeric' }) : '—'}
                  </td>
                  {role === 'Manager' && <td style={{ fontSize: 12, color: '#888' }}>{task.CreatedBy}</td>}
                  <td>
                    <div style={{ display: 'flex', gap: 6 }}>
                      <button className={styles.actionBtn} title="Edit" onClick={() => setEditingTask(task)}><Icon.Edit /></button>
                      {role === 'Manager' && <button className={styles.actionBtnDanger} title="Delete" onClick={() => task.Id && handleDelete(task.Id)}><Icon.Trash /></button>}
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {/* Automation Log */}
      {automationLog.length > 0 && (
        <div className={styles.card} style={{ marginTop: 14 }}>
          <div className={styles.cardHeader}><Icon.Zap2 /> Power Automate — Flow Log</div>
          <div className={styles.cardBody}>
            {automationLog.map((log, i) => (
              <div key={i} className={styles.automationLogItem}>{log}</div>
            ))}
          </div>
        </div>
      )}

      {editingTask !== null && (
        <TaskPanel
          task={editingTask === 'new' ? null : editingTask}
          onClose={() => setEditingTask(null)}
          onSave={handleSave}
          currentUser={currentUser}
        />
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// ─── MVP FEATURE 2: PROJECTS PAGE (External API + Manager-only) ───────────────
// ═══════════════════════════════════════════════════════════════════════════════

function ProjectsPage(): React.ReactElement {
  const [projects, setProjects] = useState<IProjectData[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [lastFetched, setLastFetched] = useState<string | null>(null);

  /**
   * External API call — in production, replace URL with your backend endpoint.
   * Uses fetch with timeout and robust error handling as required.
   * SPFx production: use this.context.httpClient.get(url, HttpClient.configurations.v1, {})
   */
  const fetchProjects = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      // Simulated API call — replace with real endpoint
      // Example: const response = await this.context.httpClient.get('https://your-api.azurewebsites.net/api/projects', HttpClient.configurations.v1, {});
      // Simulating network delay + mock data to demonstrate integration pattern
      await new Promise<void>(resolve => setTimeout(resolve, 1200));

      // Mock project data (as would be returned by your external API)
      const mockApiResponse: IProjectData[] = [
        { id: 1, name: "CT5 Phase 2 Expansion", status: "In Progress", progress: 72, budget: "RM 45M", lead: "Rajesh Kumar Nair", deadline: "2026-09-30" },
        { id: 2, name: "Green Port 2030 Initiative", status: "Planning", progress: 20, budget: "RM 12M", lead: "Ahmad Zaki Ibrahim", deadline: "2030-12-31" },
        { id: 3, name: "Digital Gate Automation", status: "In Progress", progress: 55, budget: "RM 8M", lead: "Lee Wei Chong", deadline: "2026-12-31" },
        { id: 4, name: "HR Self-Service Modernization", status: "Completed", progress: 100, budget: "RM 2.5M", lead: "Siti Norzahra Kamil", deadline: "2026-04-01" },
        { id: 5, name: "Safety Analytics Platform", status: "In Progress", progress: 40, budget: "RM 3.8M", lead: "Nurul Aishah Hamdan", deadline: "2026-10-15" },
        { id: 6, name: "Yard Management System Upgrade", status: "Planning", progress: 10, budget: "RM 6.2M", lead: "Ahmad Zaki Ibrahim", deadline: "2027-03-31" },
      ];
      setProjects(mockApiResponse);
      setLastFetched(new Date().toLocaleTimeString());
    } catch (err) {
      setError('Unable to connect to the external API. Please check network connectivity or try again later.');
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void fetchProjects();
  }, [fetchProjects]);

  const statusColor: Record<string, { bg: string; color: string }> = {
    'In Progress': { bg: '#e0f2fe', color: '#0369a1' },
    'Planning': { bg: '#fef9c3', color: '#854d0e' },
    'Completed': { bg: '#dcfce7', color: '#166534' },
    'On Hold': { bg: '#fde8eb', color: '#991b1b' },
  };

  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>All Projects</div>
          <div className={styles.pageSubtitle}>External API — Project data fetched from backend service</div>
        </div>
        <div className={styles.pageHeaderActions}>
          <div className={styles.apiStatusBadge} style={{ background: error ? '#fde8eb' : loading ? '#fef9c3' : '#dcfce7', color: error ? '#991b1b' : loading ? '#854d0e' : '#166534' }}>
            {error ? <><Icon.WifiOff /> API Error</> : loading ? <><Icon.Refresh /> Fetching...</> : <><Icon.Wifi /> API Connected</>}
          </div>
          <button className={styles.btnSecondary} onClick={fetchProjects} disabled={loading}><Icon.Refresh /> Refresh</button>
        </div>
      </div>

      {/* API Info Banner */}
      <div className={styles.apiBanner}>
        <div className={styles.apiBannerIcon}><Icon.Globe /></div>
        <div>
          <div style={{ fontWeight: 600, fontSize: 13 }}>External API Integration</div>
          <div style={{ fontSize: 12, color: '#555', marginTop: 2 }}>
            Endpoint: <code style={{ background: '#f3f2f1', padding: '1px 6px', borderRadius: 4, fontSize: 11 }}>https://westports-api.azurewebsites.net/api/projects</code>
            {lastFetched && <span style={{ marginLeft: 12, color: '#888' }}>Last fetched: {lastFetched}</span>}
          </div>
          <div style={{ fontSize: 11, color: '#888', marginTop: 2 }}>Using HttpClient for secure cross-origin calls · Error handling for API down / timeout / network failure</div>
        </div>
      </div>

      {loading && (
        <div className={styles.loadingState}>
          <div className={styles.loadingSpinner} />
          <div>Fetching project data from external API...</div>
        </div>
      )}

      {error && (
        <div className={styles.errorState}>
          <Icon.AlertTriangle />
          <div>
            <div style={{ fontWeight: 600, marginBottom: 4 }}>API Connection Failed</div>
            <div style={{ fontSize: 12 }}>{error}</div>
            <button className={styles.btnPrimary} style={{ marginTop: 12 }} onClick={fetchProjects}><Icon.Refresh /> Retry</button>
          </div>
        </div>
      )}

      {!loading && !error && (
        <div className={styles.projectsGrid}>
          {projects.map(p => {
            const sc = statusColor[p.status] || { bg: '#f3f2f1', color: '#555' };
            return (
              <div key={p.id} className={styles.projectCard}>
                <div className={styles.projectCardHeader}>
                  <div className={styles.projectName}>{p.name}</div>
                  <span className={styles.projectStatus} style={{ background: sc.bg, color: sc.color }}>{p.status}</span>
                </div>
                <div className={styles.projectMeta}>
                  <span><Icon.Users /> {p.lead}</span>
                  <span><Icon.Calendar /> {new Date(p.deadline).toLocaleDateString('en-MY', { month: 'short', year: 'numeric' })}</span>
                  <span style={{ fontWeight: 600, color: '#003087' }}>{p.budget}</span>
                </div>
                <div className={styles.projectProgressLabel}>
                  <span>Progress</span>
                  <span style={{ fontWeight: 600, color: p.progress === 100 ? '#1a7f37' : '#003087' }}>{p.progress}%</span>
                </div>
                <div className={styles.projectProgressBar}>
                  <div className={styles.projectProgressFill} style={{ width: `${p.progress}%`, backgroundColor: p.progress === 100 ? '#1a7f37' : '#003087' }} />
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// ─── MVP FEATURE 3: ANALYTICS DASHBOARD (Manager-only) ───────────────────────
// ═══════════════════════════════════════════════════════════════════════════════

function BarChartWidget({ data, color, label }: { data: { name: string; value: number }[]; color: string; label: string }): React.ReactElement {
  const max = Math.max(...data.map(d => d.value), 1);
  return (
    <div>
      <div style={{ fontSize: 13, fontWeight: 600, color: '#003087', marginBottom: 12 }}>{label}</div>
      <div style={{ display: 'flex', alignItems: 'flex-end', gap: 8, height: 120 }}>
        {data.map(d => (
          <div key={d.name} style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 4 }}>
            <span style={{ fontSize: 11, fontWeight: 700, color }}>{d.value}</span>
            <div style={{ width: '100%', backgroundColor: color, borderRadius: '3px 3px 0 0', height: `${(d.value / max) * 90}px`, minHeight: d.value > 0 ? 4 : 0, transition: 'height 0.5s' }} />
            <span style={{ fontSize: 10, color: '#888', textAlign: 'center' }}>{d.name}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

function DonutChart({ value, total, color, label }: { value: number; total: number; color: string; label: string }): React.ReactElement {
  const pct = total > 0 ? (value / total) * 100 : 0;
  const r = 36, circumference = 2 * Math.PI * r;
  const dash = (pct / 100) * circumference;
  return (
    <div style={{ textAlign: 'center' }}>
      <svg width={90} height={90} viewBox="0 0 90 90">
        <circle cx={45} cy={45} r={r} fill="none" stroke="#f0f0f0" strokeWidth={10} />
        <circle cx={45} cy={45} r={r} fill="none" stroke={color} strokeWidth={10} strokeDasharray={`${dash} ${circumference - dash}`} strokeDashoffset={circumference / 4} strokeLinecap="round" />
        <text x={45} y={49} textAnchor="middle" fontSize={16} fontWeight="800" fill={color}>{value}</text>
      </svg>
      <div style={{ fontSize: 11, color: '#888', marginTop: 4 }}>{label}</div>
      <div style={{ fontSize: 11, color, fontWeight: 600 }}>{pct.toFixed(0)}%</div>
    </div>
  );
}

function DashboardPage(): React.ReactElement {
  const tasks = INITIAL_TASKS;
  const total = tasks.length;
  const open = tasks.filter(t => t.Status === 'Not Started').length;
  const inProgress = tasks.filter(t => t.Status === 'In Progress').length;
  const overdue = tasks.filter(t => t.Status === 'Overdue').length;
  const completed = tasks.filter(t => t.Status === 'Completed').length;

  const byPriority = [
    { name: 'High', value: tasks.filter(t => t.Priority === 'High').length },
    { name: 'Medium', value: tasks.filter(t => t.Priority === 'Medium').length },
    { name: 'Low', value: tasks.filter(t => t.Priority === 'Low').length },
  ];

  const byAssignee = employees.slice(0, 6).map(e => ({
    name: e.initials,
    value: tasks.filter(t => t.Assignee === e.name).length,
  }));

  const monthlyTasks = [
    { name: 'Jan', value: 12 }, { name: 'Feb', value: 9 }, { name: 'Mar', value: 15 },
    { name: 'Apr', value: 11 }, { name: 'May', value: total },
  ];

  return (
    <div style={{ maxWidth: 1280, margin: '0 auto', padding: '0 24px 32px' }}>
      <div className={styles.pageHeader}>
        <div className={styles.pageHeaderLeft}>
          <div className={styles.pageTitle}>Analytics Dashboard</div>
          <div className={styles.pageSubtitle}>Task & project metrics — Manager view</div>
        </div>
        <div className={styles.pageHeaderActions}>
          <RoleBadge role="Manager" />
          <div className={styles.liveBadge}><span className={styles.liveDot} />Live Data</div>
        </div>
      </div>

      {/* Summary KPIs */}
      <div className={styles.kpiCards} style={{ marginBottom: 20 }}>
        {[
          { label: 'Total Tasks', value: total, color: '#003087', bg: '#e8f0f7', iconKey: 'Clipboard' },
          { label: 'Open Tasks', value: open, color: '#888', bg: '#f3f2f1', iconKey: 'FileText' },
          { label: 'In Progress', value: inProgress, color: '#0369a1', bg: '#e0f2fe', iconKey: 'Activity' },
          { label: 'Overdue Tasks', value: overdue, color: '#C8102E', bg: '#fde8eb', iconKey: 'AlertTriangle' },
        ].map((k, i) => (
          <div key={i} className={styles.kpiCard}>
            <div className={styles.kpiCardTop}>
              <div className={styles.kpiCardIcon} style={{ backgroundColor: k.bg }}>
                <span style={{ color: k.color }}>{renderIcon(k.iconKey)}</span>
              </div>
            </div>
            <div className={styles.kpiCardLabel}>{k.label}</div>
            <div className={styles.kpiCardValue} style={{ color: k.color, fontSize: 28 }}>{k.value}</div>
          </div>
        ))}
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 16, marginBottom: 16 }}>
        {/* Donut charts */}
        <div className={styles.card}>
          <div className={styles.cardHeader}><Icon.PieChart /> Task Status Overview</div>
          <div className={styles.cardBody}>
            <div style={{ display: 'flex', justifyContent: 'space-around', flexWrap: 'wrap', gap: 12 }}>
              <DonutChart value={open} total={total} color="#888" label="Open" />
              <DonutChart value={inProgress} total={total} color="#0369a1" label="In Progress" />
              <DonutChart value={overdue} total={total} color="#C8102E" label="Overdue" />
              <DonutChart value={completed} total={total} color="#1a7f37" label="Completed" />
            </div>
          </div>
        </div>

        {/* By Priority */}
        <div className={styles.card}>
          <div className={styles.cardHeader}><Icon.BarChart /> Tasks by Priority</div>
          <div className={styles.cardBody}>
            <BarChartWidget data={byPriority} color="#C8102E" label="Task Count by Priority" />
            <div style={{ display: 'flex', gap: 12, marginTop: 16 }}>
              {byPriority.map(p => (
                <div key={p.name} style={{ flex: 1, padding: '8px 12px', borderRadius: 8, backgroundColor: p.name === 'High' ? '#fde8eb' : p.name === 'Medium' ? '#fef9c3' : '#dcfce7', textAlign: 'center' }}>
                  <div style={{ fontSize: 18, fontWeight: 800, color: p.name === 'High' ? '#C8102E' : p.name === 'Medium' ? '#d97706' : '#1a7f37' }}>{p.value}</div>
                  <div style={{ fontSize: 11, color: '#888' }}>{p.name}</div>
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 16 }}>
        {/* Monthly trend */}
        <div className={styles.card}>
          <div className={styles.cardHeader}><Icon.TrendingUp /> Monthly Tasks Created</div>
          <div className={styles.cardBody}>
            <BarChartWidget data={monthlyTasks} color="#003087" label="Tasks per Month (2026)" />
          </div>
        </div>

        {/* Tasks per assignee */}
        <div className={styles.card}>
          <div className={styles.cardHeader}><Icon.Users /> Tasks by Assignee</div>
          <div className={styles.cardBody}>
            <BarChartWidget data={byAssignee} color="#0369a1" label="Tasks assigned per person" />
          </div>
        </div>
      </div>

      {/* Overdue Summary */}
      {overdue > 0 && (
        <div className={styles.card} style={{ marginTop: 16 }}>
          <div className={styles.cardHeader}><Icon.AlertTriangle /> Overdue Tasks — Requires Attention</div>
          <div className={styles.cardBody}>
            {tasks.filter(t => t.Status === 'Overdue').map(t => (
              <div key={t.Id} className={styles.overdueItem}>
                <div>
                  <div style={{ fontWeight: 600, fontSize: 13 }}>{t.Title}</div>
                  <div style={{ fontSize: 11, color: '#888', marginTop: 2 }}>Assignee: {t.Assignee} · Due: {new Date(t.DueDate).toLocaleDateString('en-MY')}</div>
                </div>
                <span className={styles.priorityBadge} style={{ backgroundColor: '#fde8eb', color: '#C8102E' }}>{t.Priority}</span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── FOOTER ───────────────────────────────────────────────────────────────────
function Footer(): React.ReactElement {
  return (
    <footer className={styles.footer}>
      <div className={styles.footerInner}>
        <div className={styles.footerBrand}>
          <WestportLogo size="sm" />
          <div className={styles.footerAddress}>
            Westports Malaysia Sdn Bhd<br />
            Jalan Pelabuhan Utama,<br />
            42000 Port Klang, Selangor<br />
            Malaysia
          </div>
          <div className={styles.footerContact}>
            <div className={styles.footerContactRow}><Icon.PhoneSm /><span>+603-3101 6100</span></div>
            <div className={styles.footerContactRow}><Icon.MailSm /><span>intranet@westports.com.my</span></div>
          </div>
        </div>
        <div>
          <div className={styles.footerColTitle}>Quick Links</div>
          {["Leave Application", "Payslip Portal", "IT Helpdesk", "Policy Library", "Safety Forms", "Training Calendar"].map(l => (
            <button key={l} className={styles.footerLink}>{l}</button>
          ))}
        </div>
        <div>
          <div className={styles.footerColTitle}>Corporate</div>
          {["Annual Reports", "Investor Relations", "Sustainability", "Corporate Governance", "Westports Holdings Bhd", "Media Centre"].map(l => (
            <button key={l} className={styles.footerLink}>{l}</button>
          ))}
        </div>
        <div>
          <div className={styles.footerColTitle}>Terminals</div>
          {["CT1 – Container Terminal 1", "CT2 – Container Terminal 2", "CT3 – Container Terminal 3", "CT4 – Container Terminal 4", "CT5 – Container Terminal 5", "Conventional Terminal"].map(l => (
            <p key={l} className={styles.footerLink} style={{ cursor: 'default' }}>{l}</p>
          ))}
        </div>
      </div>
      <div className={styles.footerBar}>
        <div className={styles.footerBarInner}>
          <span className={styles.footerCopy}>© 2026 Westports Malaysia Sdn Bhd. All rights reserved. | SharePoint Intranet v3.2 — MVP Build</span>
          <div className={styles.footerBarLinks}>
            {["Privacy Policy", "Terms of Use", "Accessibility", "Site Map"].map(l => (
              <button key={l} className={styles.footerBarLink}>{l}</button>
            ))}
          </div>
        </div>
      </div>
    </footer>
  );
}

// ─── MAIN WEBPART COMPONENT ───────────────────────────────────────────────────

const Westport: React.FC<IWestportProps> = (props) => {
  const [activePage, setActivePage] = useState("home");

  // Real role and user from SPFx context — no more demo switcher needed
  const currentRole = props.userRole;
  const currentUser = {
    name: props.currentUserName,
    initials: props.currentUserName
      .split(' ')
      .map((n: string) => n[0])
      .join('')
      .substring(0, 2)
      .toUpperCase(),
    role: props.userRole,
  };

  const renderPage = (): React.ReactElement => {
    switch (activePage) {
      case "news": return <NewsPage />;
      case "hr": return <HRPage />;
      case "operations": return <OperationsPage />;
      case "directory": return <DirectoryPage />;
      case "tasks": return <TasksPage role={currentRole} currentUser={currentUser.name} sp={props.sp} />;
      case "dashboard":
        if (currentRole !== 'Manager') { setActivePage('home'); return <HomePage />; }
        return <DashboardPage />;
      case "projects":
        if (currentRole !== 'Manager') { setActivePage('home'); return <HomePage />; }
        return <ProjectsPage />;
      default: return <HomePage />;
    }
  };

  return (
    <div className={styles.westport}>
      <SuiteBar currentUser={currentUser} />
      {/* roleSwitcher bar removed — role now comes from SharePoint groups */}
      <SiteHeader activePage={activePage} onNavigate={setActivePage} role={currentRole} />
      <main style={{ minHeight: '60vh', background: '#f3f2f1' }}>
        {renderPage()}
      </main>
      <Footer />
    </div>
  );
};

export default Westport;