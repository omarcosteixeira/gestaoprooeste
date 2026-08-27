import React, { useState, useEffect, useMemo } from "react";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import { initializeApp, getApp } from "firebase/app";
import {
  onAuthStateChanged,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  signOut,
  sendPasswordResetEmail,
  updatePassword,
  updateProfile,
  getAuth,
  User,
} from "firebase/auth";
import {
  collection,
  query,
  onSnapshot,
  addDoc,
  updateDoc,
  doc,
  deleteDoc,
  serverTimestamp,
  where,
  or,
  limit,
  orderBy,
  getDoc,
  setDoc,
  getDocs,
  writeBatch,
} from "firebase/firestore";
import {
  LayoutDashboard,
  UserPlus,
  History,
  Database,
  GraduationCap,
  Settings,
  LogOut,
  Plus,
  Trash2,
  ExternalLink,
  CheckCircle2,
  XCircle,
  Phone,
  Search,
  Users,
  User as UserIcon,
  TrendingUp,
  Calendar,
  Download,
  Upload,
  Menu,
  X,
  Check,
  ChevronRight,
  AlertCircle,
  FileText,
  Clock,
  Calculator,
  LayoutGrid,
  List,
  ShieldCheck,
  Megaphone,
  Sun,
  Edit2,
  Share2,
  Edit,
  Save,
  MapPin,
  Lock,
  Unlock,
  Circle,
  KeyRound,
  Building2,
  MessageSquare,
  PhoneOutgoing,
  Mail,
  Globe,
  Copy,
  Bot,
  Send,
  Bell,
  Monitor,
  Maximize,
  Cloud,
  RefreshCw,
  Play,
  Pause,
  ChevronUp,
  ChevronDown,
  Target,
  Cake,
  CheckSquare,
  Square,
  Coins,
  BookOpen,
  Briefcase,
  Boxes,
  Smartphone,
  Chrome,
  BarChart3,
  Eye,
  EyeOff,
  UserMinus,
  Wrench,
  Hash,
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import {
  auth,
  db,
  COLLECTIONS,
  handleFirestoreError,
  OperationType,
  secondaryAuth,
  firebaseConfigPrincipal,
  firebaseConfigComercial,
} from "./firebase";
import {
  cn,
  formatPhone,
  getWhatsAppUrl,
  validateCPF,
  formatCPF,
} from "./lib/utils";
import * as XLSX from "xlsx";
import { EmailMarketingView } from "./components/EmailMarketingView";
import { RelatoriosView } from "./components/RelatoriosView";
import { ControleConcorrenciaView } from "./components/ControleConcorrenciaView";
import Mapa3D from "./components/Mapa3D";
import {
  UserProfile,
  SalesContact,
  Lead,
  BaseEntry,
  GapEntry,
  PlannerTask,
  LinkUtil,
  UserRole,
  FiesProuniEntry,
  FiesProuniVaga,
  Campanha,
  BomDiaCaptacao,
  ForecastCaptacao,
  BomDiaMetrics,
  PeriodoCaptacao,
  CalendarioAcao,
  EmpresaParceira,
  WhatsAppMessage,
  MapaoAcademicoEntry,
  BaseDisparoEntry,
  BotConfig,
  MetaDia,
  MetaSM,
  MetaCurso,
  QgLigacao,
  SolicitacaoFolga,
  CursoDisponivel,
  InsumoPedido,
  InsumoEstoque,
  InsumoBaixa,
  InsumoPedidoComercial,
  InsumoEstoqueComercial,
  IsencaoEntry,
  ControleConcorrencia,
  PedidoCursoEntry,
  Ligacao,
  AnalysisScheme,
  PeriodAnalysis,
  SolicitacaoManutencao
} from "./types";
import { OPENROUTER_MODELS } from "./ai-config";
import CrescimentoAnualAdmin from "./components/CrescimentoAnualAdmin";
import { ProfileModal } from "./components/ProfileModal";
import { PublicRegistrationForm } from "./components/PublicRegistrationForm";
import { FormulariosView } from "./components/FormulariosView";
import { PublicCustomForm } from "./components/PublicCustomForm";
import { PublicInsumoForm } from "./components/PublicInsumoForm";
import { PublicMaintenanceForm } from "./components/PublicMaintenanceForm";
import { PublicPedidoCursoForm } from "./components/PublicPedidoCursoForm";
import { MessageTemplateModal } from "./components/MessageTemplateModal";
import { CursosDisponiveisView } from "./components/CursosDisponiveisView";
import { ControleInsumosView } from "./components/ControleInsumosView";
import { SolicitacoesManutencaoView } from "./components/SolicitacoesManutencaoView";
import { ControleInsumosComercialView } from "./components/ControleInsumosComercialView";
import { WhatsAppMessageEditor } from "./components/WhatsAppMessageEditor";
import { AdminFuncionariosView } from "./components/AdminFuncionariosView";
import { IsencoesView } from "./components/IsencoesView";
import { WhatsAppMessageSelector } from "./components/WhatsAppMessageSelector";
import { MultiSelect } from "./components/MultiSelect";
import { EvasaoView } from "./components/EvasaoView";
import NovasOportunidadesView from "./components/NovasOportunidadesView";
import ControleLigacoesView from "./components/ControleLigacoesView";
import CRMView from "./components/CRMView";
import MetaSMView from "./components/MetaSMView";
import MetaCursosView from "./components/MetaCursosView";

// --- Helpers ---
export const replaceMessageVariables = (
  template: string,
  lead: any,
): string => {
  if (!template) return "";
  let text = template;
  text = text.replace(/\[nome\]/gi, lead.nome || "");
  text = text.replace(/\[curso\]/gi, lead.curso || lead.cursoInteresse || "");
  text = text.replace(/\[matr[iÃ­]cula\]/gi, lead.numeroMatricula || "");

  // Novas variÃ¡veis
  text = text.replace(
    /\[unidade\]/gi,
    lead.unidade || lead.nome_unidade || "nossa unidade",
  );
  text = text.replace(
    /\[data_contato\]/gi,
    new Date().toLocaleDateString("pt-BR"),
  );

  const hour = new Date().getHours();
  const saudacao =
    hour < 12 ? "Bom dia" : hour < 18 ? "Boa tarde" : "Boa noite";
  text = text.replace(/\[saudacao\]/gi, saudacao);

  if (lead.missingDocs) {
    text = text.replace(
      /\[pendencias\]/gi,
      Array.isArray(lead.missingDocs)
        ? lead.missingDocs.join(", ")
        : lead.missingDocs,
    );
  }

  return text;
};

const exportToExcel = (data: any[], fileName: string) => {
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Dados");
  XLSX.writeFile(workbook, `${fileName}.xlsx`);
};

const exportToCSV = (data: any[], fileName: string) => {
  if (data.length === 0) return;
  const headers = Object.keys(data[0]);
  const csvContent = [
    headers.join(","),
    ...data.map((row) =>
      headers.map((header) => JSON.stringify(row[header])).join(","),
    ),
  ].join("\n");

  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const link = document.createElement("a");
  const url = URL.createObjectURL(blob);
  link.setAttribute("href", url);
  link.setAttribute("download", `${fileName}.csv`);
  link.style.visibility = "hidden";
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
};

const importFromExcel = (file: File, callback: (data: any[]) => void) => {
  const reader = new FileReader();
  reader.onload = (e) => {
    const bstr = e.target?.result;
    const workbook = XLSX.read(bstr, { type: "binary" });
    const worksheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[worksheetName];
    const data = XLSX.utils.sheet_to_json(worksheet);
    callback(data);
  };
  reader.readAsBinaryString(file);
};

// Component WhatsAppMessageSelector moved to src/components/WhatsAppMessageSelector.tsx

// --- Constants ---
const HOLIDAYS = [
  "2024-01-01",
  "2024-03-29",
  "2024-04-21",
  "2024-05-01",
  "2024-05-30",
  "2024-07-09",
  "2024-09-07",
  "2024-10-12",
  "2024-11-02",
  "2024-11-15",
  "2024-11-20",
  "2024-12-25",
  "2025-01-01",
  "2025-04-18",
  "2025-04-21",
  "2025-05-01",
  "2025-06-19",
  "2025-09-07",
  "2025-10-12",
  "2025-11-02",
  "2025-11-15",
  "2025-11-20",
  "2025-12-25",
  "2026-01-01",
  "2026-04-03",
  "2026-04-21",
  "2026-05-01",
  "2026-06-04",
  "2026-09-07",
  "2026-10-12",
  "2026-11-02",
  "2026-11-15",
  "2026-11-20",
  "2026-12-25",
];

const getWorkingDaysRemaining = (endDateStr: string) => {
  const hoje = new Date();
  hoje.setHours(0, 0, 0, 0);
  const dataFim = new Date(endDateStr);
  dataFim.setHours(0, 0, 0, 0);

  if (dataFim < hoje) return 0;

  let count = 0;
  let curDate = new Date(hoje.getTime());
  // Start counting from today if it's a working day
  while (curDate <= dataFim) {
    const dayOfWeek = curDate.getDay(); // 0 = Sunday
    const dateString = curDate.toISOString().split("T")[0];
    const isSunday = dayOfWeek === 0;
    const isHoliday = HOLIDAYS.includes(dateString);

    if (!isSunday && !isHoliday) {
      count++;
    }
    curDate.setDate(curDate.getDate() + 1);
  }
  return count;
};

const getWorkingDaysBetween = (startDateStr: string, endDateStr: string) => {
  const start = new Date(startDateStr);
  start.setHours(0, 0, 0, 0);
  const end = new Date(endDateStr);
  end.setHours(0, 0, 0, 0);

  if (end < start) return 0;

  let count = 0;
  let curDate = new Date(start.getTime());
  while (curDate <= end) {
    const dayOfWeek = curDate.getDay();
    const dateString = curDate.toISOString().split("T")[0];
    const isSunday = dayOfWeek === 0;
    const isHoliday = HOLIDAYS.includes(dateString);

    if (!isSunday && !isHoliday) {
      count++;
    }
    curDate.setDate(curDate.getDate() + 1);
  }
  return count;
};

const formatLocalDateString = (dateStr: string) => {
  if (!dateStr) return "";
  const dateOnly = dateStr.split("T")[0];
  if (dateOnly.includes("-")) {
    const parts = dateOnly.split("-");
    if (parts.length === 3) {
      return `${parts[2]}/${parts[1]}/${parts[0]}`;
    }
  }
  return dateStr;
};

export const ROLES: Record<string, UserRole> = {
  ADMIN_MASTER: "Admin Master",
  PROMOTOR: "Promotor",
  FDV: "FDV",
  SALA_MATRICULA: "Sala de MatrÃ­cula",
  QG: "QG",
  LIDER_FDV: "LÃ­der/FDV",
  SSA: "SSA",
  GESTOR_UNIDADE: "Gestor Unidade",
  GESTOR_COMERCIAL: "Gestor Comercial",
  ACADEMICO: "AcadÃªmico",
  PROMOTOR_RUA: "Promotor/rua",
  GESTOR_COMERCIAL_COMERCIAL: "Gerente Comercial (Comercial)",
  FDV_COMERCIAL: "FDV (Comercial)",
  FINANCEIRO: "Financeiro",
  TECNICO: "TÃ©cnico",
  REGIONAL: "Regional",
};

const VIEW_PERMISSIONS: Record<string, UserRole[]> = {
  dashboard: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.ACADEMICO,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.FDV_COMERCIAL,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
  ],
  formularios: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  relatorios: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  cadastro: [
    ROLES.ADMIN_MASTER,
    ROLES.PROMOTOR,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  historico: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  bases: [
    ROLES.ADMIN_MASTER,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_UNIDADE,
    ROLES.FDV,
    ROLES.FDV_COMERCIAL,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
  ],
  gap: [ROLES.ADMIN_MASTER, ROLES.SALA_MATRICULA, ROLES.LIDER_FDV, ROLES.GESTOR_UNIDADE],
  fiesProuni: [
    ROLES.ADMIN_MASTER,
    ROLES.SALA_MATRICULA,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
  ],
  campanhas: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.ACADEMICO,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.FDV_COMERCIAL,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
  ],
  calendario: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  empresas: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.QG,
    ROLES.SSA,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
  ],
  calculo: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.PROMOTOR,
    ROLES.SSA,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  mapao: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.ACADEMICO,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.FDV_COMERCIAL,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
  ],
  basesDisparo: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
  ],
  basesRenovacao: [ROLES.ADMIN_MASTER, ROLES.LIDER_FDV, ROLES.SSA],
  avisos: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.PROMOTOR,
    ROLES.ACADEMICO,
  ],
  emailMarketing: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  controleConcorrencia: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_UNIDADE,
    ROLES.FDV,
    ROLES.FDV_COMERCIAL,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FINANCEIRO,
  ],
  admin: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
  ],
  crm: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
  ],
  controlePagamentos: [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_UNIDADE,
  ],
  evasao: [
    ROLES.ADMIN_MASTER,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.LIDER_FDV,
    ROLES.FDV,
    ROLES.FDV_COMERCIAL,
    ROLES.SALA_MATRICULA,
  ],
  cursos: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
    ROLES.LIDER_FDV,
    ROLES.SSA,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.ACADEMICO,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.FDV_COMERCIAL,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
  ],
  solicitacaoManutencao: Object.values(ROLES),
  controleInsumos: [
    ROLES.ADMIN_MASTER,
    ROLES.ACADEMICO,
    ROLES.FINANCEIRO,
    ROLES.TECNICO,
    ROLES.GESTOR_UNIDADE,
    ROLES.LIDER_FDV,
  ],
  controleInsumosComercial: [
    ROLES.ADMIN_MASTER,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.LIDER_FDV,
    ROLES.FINANCEIRO,
  ],
  isencoes: [
    ROLES.ADMIN_MASTER,
    ROLES.SALA_MATRICULA,
    ROLES.LIDER_FDV,
    ROLES.FDV,
    ROLES.GESTOR_UNIDADE,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.FDV_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ],
  controleLigacoes: [
    ROLES.ADMIN_MASTER,
    ROLES.GESTOR_COMERCIAL,
    ROLES.REGIONAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
    ROLES.LIDER_FDV,
    ROLES.FDV,
    ROLES.FDV_COMERCIAL,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.SALA_MATRICULA,
    ROLES.QG,
  ],
};

// --- Components ---
function PasswordChangeModal({ onComplete }: { onComplete: () => void }) {
  const [newPassword, setNewPassword] = useState("");
  const [confirmPassword, setConfirmPassword] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (newPassword.length < 6) {
      setError("A senha deve ter pelo menos 6 caracteres.");
      return;
    }
    if (newPassword !== confirmPassword) {
      setError("As senhas nÃ£o coincidem.");
      return;
    }

    setLoading(true);
    setError("");
    try {
      if (auth.currentUser) {
        await updatePassword(auth.currentUser, newPassword);
        onComplete();
      }
    } catch (err: any) {
      setError("Erro ao atualizar senha. Tente sair e entrar novamente.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-md z-[100] flex items-center justify-center p-4">
      <motion.div
        initial={{ opacity: 0, y: 20 }}
        animate={{ opacity: 1, y: 0 }}
        className="bg-white p-8 rounded-3xl shadow-2xl border border-slate-100 max-w-md w-full"
      >
        <div className="w-16 h-16 bg-blue-100 text-blue-600 rounded-2xl flex items-center justify-center mb-6">
          <KeyRound size={32} />
        </div>
        <h2 className="text-2xl font-bold text-slate-900 mb-2">
          Troca de Senha ObrigatÃ³ria
        </h2>
        <p className="text-slate-500 mb-6">
          Para sua seguranÃ§a, vocÃª deve alterar sua senha padrÃ£o antes de
          continuar.
        </p>

        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="block text-xs font-bold text-slate-500 mb-1">
              Nova Senha
            </label>
            <input
              type="password"
              required
              value={newPassword}
              onChange={(e) => setNewPassword(e.target.value)}
              className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
              placeholder="MÃ­nimo 6 caracteres"
            />
          </div>
          <div>
            <label className="block text-xs font-bold text-slate-500 mb-1">
              Confirmar Nova Senha
            </label>
            <input
              type="password"
              required
              value={confirmPassword}
              onChange={(e) => setConfirmPassword(e.target.value)}
              className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
            />
          </div>

          {error && (
            <div className="p-3 bg-rose-50 text-rose-600 text-xs font-bold rounded-xl flex items-center space-x-2">
              <AlertCircle size={14} />
              <span>{error}</span>
            </div>
          )}

          <button
            type="submit"
            disabled={loading}
            className="w-full bg-blue-600 text-white py-4 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 disabled:opacity-50"
          >
            {loading ? "Atualizando..." : "Atualizar Senha"}
          </button>
        </form>
      </motion.div>
    </div>
  );
}

const Toast = ({
  message,
  type,
  onClose,
}: {
  message: string;
  type: "success" | "error";
  onClose: () => void;
}) => (
  <motion.div
    initial={{ x: 100, opacity: 0 }}
    animate={{ x: 0, opacity: 1 }}
    exit={{ x: 100, opacity: 0 }}
    className={cn(
      "fixed top-5 right-5 z-50 p-4 rounded-lg shadow-lg flex items-center space-x-2 text-white",
      type === "success" ? "bg-emerald-600" : "bg-rose-600",
    )}
  >
    {type === "success" ? (
      <CheckCircle2 size={20} />
    ) : (
      <AlertCircle size={20} />
    )}
    <span className="font-medium">{message}</span>
    <button onClick={onClose} className="ml-2 hover:opacity-80">
      <X size={16} />
    </button>
  </motion.div>
);

function MapaoAcademicoView({
  mapao,
  onToast,
  profile,
}: {
  mapao: MapaoAcademicoEntry[];
  onToast: (m: string, t?: "success" | "error") => void;
  profile: UserProfile;
}) {
  const [showModal, setShowModal] = useState(false);
  const [editingEntry, setEditingEntry] = useState<MapaoAcademicoEntry | null>(
    null,
  );

  const defaultDisciplina = {
    codDisc: "",
    disciplina: "",
    dia: "Segunda-feira",
    horario: "",
    turma: "",
    tipoDisciplina: "PRESENCIAL",
    professor: "",
    matricula: "",
    observacao: "",
    linkAula: "",
  };

  const [formData, setFormData] = useState<Partial<MapaoAcademicoEntry>>({
    modalidade: "Presencial",
    tipoCurso: "GRADUACAO",
    periodo: "",
    semestre: "",
    disciplinas: [{ ...defaultDisciplina }],
  });
  const [expandedCards, setExpandedCards] = useState<Record<string, boolean>>({});
  
  // Filters
  const [filterCurso, setFilterCurso] = useState("");
  const [filterPeriodo, setFilterPeriodo] = useState("");
  const [filterSemestre, setFilterSemestre] = useState("");
  const [filterTipoCurso, setFilterTipoCurso] = useState("");

  const toggleExpand = (id: string) => {
    setExpandedCards(prev => ({ ...prev, [id]: !prev[id] }));
  };


  const handleShareCard = async (cardId: string, cardName: string) => {
    const element = document.getElementById(`mapao-card-${cardId}`);
    if (!element) return;
    try {
      onToast("Gerando PDF, aguarde...", "success");
      const canvas = await html2canvas(element, { backgroundColor: '#ffffff', scale: 1, useCORS: true, logging: false });
      if (canvas.width === 0 || canvas.height === 0) {
        throw new Error("Canvas gerado estÃ¡ vazio (tamanho 0). O elemento pode estar oculto.");
      }
      const imgData = canvas.toDataURL('image/jpeg', 0.9);
      if (typeof jsPDF !== "function") throw new Error("jsPDF nÃ£o carregado corretamente");
      // Fallback for jspdf format
      const pdf = new jsPDF({
        orientation: canvas.width > canvas.height ? 'landscape' : 'portrait',
        unit: 'px',
        format: [canvas.width, canvas.height]
      });
      pdf.addImage(imgData, 'JPEG', 0, 0, canvas.width, canvas.height);
      const safeName = cardName.replace(/[^a-zA-Z0-9]/g, '_');
      pdf.save(`mapao-${safeName}.pdf`);
      onToast("PDF gerado com sucesso!", "success");
    } catch (error: any) {
      console.error('Failed to generate PDF', error);
      onToast(`Erro ao gerar PDF: ${error.message || "Erro desconhecido"}`, "error");
    }
  };

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();

    const isDuplicate = mapao.some(
      (m) =>
        m.curso?.toLowerCase() === formData.curso?.toLowerCase() &&
        m.modalidade === formData.modalidade &&
        m.periodo === formData.periodo &&
        m.id !== editingEntry?.id,
    );

    if (isDuplicate) {
      onToast(
        "Este curso/modalidade/perÃ­odo jÃ¡ estÃ¡ cadastrado no MapÃ£o.",
        "error",
      );
      return;
    }

    try {
      if (editingEntry) {
        await updateDoc(doc(db, COLLECTIONS.MAPAO_ACADEMICO, editingEntry.id), {
          ...formData,
          createdAt: serverTimestamp(),
        });
        onToast("Registro atualizado!");
      } else {
        await addDoc(collection(db, COLLECTIONS.MAPAO_ACADEMICO), {
          ...formData,
          createdAt: serverTimestamp(),
        });
        onToast("Registro cadastrado!");
      }
      setShowModal(false);
      setEditingEntry(null);
      setFormData({
        modalidade: "Presencial",
        tipoCurso: "GRADUACAO",
        periodo: "",
        semestre: "",
        disciplinas: [{ ...defaultDisciplina }],
      });
    } catch (err: any) {
      onToast("Erro ao salvar.", "error");
    }
  };

  const handleDuplicate = async (entry: MapaoAcademicoEntry) => {
    try {
      const { id, ...data } = entry;
      await addDoc(collection(db, COLLECTIONS.MAPAO_ACADEMICO), {
        ...data,
        createdAt: serverTimestamp(),
      });
      onToast("Registro duplicado!");
    } catch (err: any) {
      onToast("Erro ao duplicar.", "error");
    }
  };

  const handleAddDisciplina = () => {
    if (formData.disciplinas && formData.disciplinas.length < 7) {
      setFormData((prev) => ({
        ...prev,
        disciplinas: [...(prev.disciplinas || []), { ...defaultDisciplina }],
      }));
    }
  };

  const handleRemoveDisciplina = (index: number) => {
    const newDisciplinas = [...(formData.disciplinas || [])];
    newDisciplinas.splice(index, 1);
    setFormData((prev) => ({ ...prev, disciplinas: newDisciplinas }));
  };

  const handleChangeDisciplina = (
    index: number,
    field: string,
    value: string,
  ) => {
    const newDisciplinas: any = [...(formData.disciplinas || [])];
    newDisciplinas[index][field] = value;
    if (field === "dia" && value === "Virtual") {
      newDisciplinas[index].horario = "";
    }
    setFormData((prev) => ({ ...prev, disciplinas: newDisciplinas }));
  };

  const handleExport = () => {
    const exportData: any[] = [];
    mapao.forEach(m => {
      const disciplinas = m.disciplinas || [];
      if (disciplinas.length === 0) {
        exportData.push({
          Modalidade: m.modalidade,
          Curso: m.curso,
          PerÃ­odo: m.periodo,
          "Tipo Curso": m.tipoCurso,
          "CÃ³d. Disciplina": "",
          Disciplina: "",
          Dia: "",
          HorÃ¡rio: "",
          Turma: "",
          "Tipo Disciplina": "",
          Professor: "",
          MatrÃ­cula: "",
          ObservaÃ§Ã£o: "",
          "Link Aula": ""
        });
      } else {
        disciplinas.forEach(d => {
          exportData.push({
            Modalidade: m.modalidade,
            Curso: m.curso,
            PerÃ­odo: m.periodo,
            "Tipo Curso": m.tipoCurso,
            "CÃ³d. Disciplina": d.codDisc,
            Disciplina: d.disciplina,
            Dia: d.dia,
            HorÃ¡rio: d.horario,
            Turma: d.turma,
            "Tipo Disciplina": d.tipoDisciplina,
            Professor: d.professor,
            MatrÃ­cula: d.matricula,
            ObservaÃ§Ã£o: d.observacao,
            "Link Aula": d.linkAula || ""
          });
        });
      }
    });
    exportToExcel(exportData, "Mapao_Academico");
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      try {
        const getVal = (row: any, ...keys: string[]) => {
          const rowKeys = Object.keys(row);
          for (const key of keys) {
            const foundKey = rowKeys.find(
              (k) => k.toLowerCase() === key.toLowerCase(),
            );
            if (foundKey && row[foundKey] !== undefined) return row[foundKey];
          }
          return "";
        };

        const map = new Map<string, any>();
        
        data.forEach((row: any) => {
          const curso = String(getVal(row, "curso") || "").trim();
          const modalidade = String(getVal(row, "modalidade") || "").trim();
          const periodo = String(getVal(row, "perÃ­odo", "periodo") || "").trim();
          
          if (!curso) return; 
          
          const key = `${curso.toLowerCase()}|${modalidade.toLowerCase()}|${periodo.toLowerCase()}`;
          
          if (!map.has(key)) {
            map.set(key, {
              curso,
              modalidade: modalidade || "Presencial",
              periodo,
              tipoCurso: String(getVal(row, "tipo curso", "tipocurso") || "GRADUACAO").trim(),
              disciplinas: []
            });
          }
          
          const entry = map.get(key);
          const disciplina = String(getVal(row, "disciplina") || "").trim();
          
          if (disciplina) {
            entry.disciplinas.push({
              codDisc: String(getVal(row, "cÃ³d. disciplina", "cod disciplina", "coddisc") || "").trim(),
              disciplina,
              dia: String(getVal(row, "dia") || "").trim() || "Segunda-feira",
              horario: String(getVal(row, "horÃ¡rio", "horario") || "").trim(),
              turma: String(getVal(row, "turma") || "").trim(),
              tipoDisciplina: String(getVal(row, "tipo disciplina", "tipodisciplina") || "").trim() || "PRESENCIAL",
              professor: String(getVal(row, "professor") || "").trim(),
              matricula: String(getVal(row, "matrÃ­cula", "matricula") || "").trim(),
              observacao: String(getVal(row, "observaÃ§Ã£o", "observacao") || "").trim(),
              linkAula: String(getVal(row, "link aula", "linkaula") || "").trim()
            });
          }
        });
        
        let importedCount = 0;
        const newEntries = Array.from(map.values());
        
        for (const item of newEntries) {
          const isDuplicate = mapao.some(
            (m) =>
              m.curso?.toLowerCase() === item.curso?.toLowerCase() &&
              m.modalidade?.toLowerCase() === item.modalidade?.toLowerCase() &&
              m.periodo?.toLowerCase() === item.periodo?.toLowerCase()
          );

          if (!isDuplicate) {
            await addDoc(collection(db, COLLECTIONS.MAPAO_ACADEMICO), {
              ...item,
              createdAt: serverTimestamp(),
            });
            importedCount++;
          }
        }
                
        onToast(`${importedCount} novos registros importados com sucesso!`, "success");
      } catch (err: any) {
        onToast("Erro ao importar arquivo.", "error");
      }
    });
    
    e.target.value = ''; // Reset input
  };

  const canEdit = true;

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800 tracking-tight">
            MapÃ£o AcadÃªmico
          </h2>
          <p className="text-sm text-slate-500">
            GestÃ£o de cursos, disciplinas e horÃ¡rios
          </p>
        </div>

        {canEdit && (
          <div className="flex gap-2">
            <input
              type="file"
              accept=".xlsx, .xls"
              className="hidden"
              id="import-mapao-file"
              onChange={handleImport}
            />
            <label
              htmlFor="import-mapao-file"
              className="cursor-pointer bg-slate-100 text-slate-700 px-4 py-2.5 rounded-2xl font-bold hover:bg-slate-200 transition-all flex items-center space-x-2"
            >
              <Upload size={18} />
              <span className="hidden sm:inline">Importar</span>
            </label>
            <button
              onClick={handleExport}
              className="bg-slate-100 text-slate-700 px-4 py-2.5 rounded-2xl font-bold hover:bg-slate-200 transition-all flex items-center space-x-2"
            >
              <Download size={18} />
              <span className="hidden sm:inline">Exportar</span>
            </button>
            <button
              onClick={() => {
                setEditingEntry(null);
                setFormData({
                  modalidade: "Presencial",
                  tipoCurso: "GRADUACAO",
                  disciplinas: [{ ...defaultDisciplina }],
                });
                setShowModal(true);
              }}
              className="bg-blue-600 text-white px-6 py-2.5 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 flex items-center space-x-2"
            >
              <Plus size={20} />
              <span>Novo Cadastro</span>
            </button>
          </div>
        )}

      </div>

      {/* Filter Bar */}
      <div className="bg-white p-4 rounded-3xl border border-slate-100 shadow-sm flex flex-col md:flex-row gap-4 mb-6">
        <div className="flex-1 relative">
          <Search size={18} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            placeholder="Filtrar por Curso"
            value={filterCurso}
            onChange={(e) => setFilterCurso(e.target.value)}
            className="w-full pl-11 pr-4 py-3 rounded-2xl border border-slate-200 outline-none font-bold text-sm text-slate-700 focus:ring-2 focus:ring-blue-500"
          />
        </div>
        <div className="flex-1">
          <input
            type="text"
            placeholder="Filtrar por PerÃ­odo"
            value={filterPeriodo}
            onChange={(e) => setFilterPeriodo(e.target.value)}
            className="w-full px-4 py-3 rounded-2xl border border-slate-200 outline-none font-bold text-sm text-slate-700 focus:ring-2 focus:ring-blue-500"
          />
        </div>
        <div className="w-full md:w-48 shrink-0">
          <select
            value={filterSemestre}
            onChange={(e) => setFilterSemestre(e.target.value)}
            className="w-full px-4 py-3 rounded-2xl border border-slate-200 outline-none font-bold text-sm text-slate-700 focus:ring-2 focus:ring-blue-500"
          >
            <option value="">Qualquer Semestre</option>
            <option value="1Âº">1Âº</option>
            <option value="2Âº">2Âº</option>
            <option value="3Âº">3Âº</option>
            <option value="4Âº">4Âº</option>
            <option value="5Âº">5Âº</option>
            <option value="6Âº">6Âº</option>
            <option value="7Âº">7Âº</option>
            <option value="8Âº">8Âº</option>
            <option value="9Âº">9Âº</option>
            <option value="10Âº">10Âº</option>
          </select>
        </div>
        <div className="w-full md:w-48 shrink-0">
          <select
            value={filterTipoCurso}
            onChange={(e) => setFilterTipoCurso(e.target.value)}
            className="w-full px-4 py-3 rounded-2xl border border-slate-200 outline-none font-bold text-sm text-slate-700 focus:ring-2 focus:ring-blue-500"
          >
            <option value="">Qualquer Tipo</option>
            <option value="GRADUACAO">GRADUAÃ‡ÃƒO</option>
            <option value="TECNICO">TÃ‰CNICO</option>
          </select>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 xl:grid-cols-3 gap-6">
        {mapao.filter((entry) => {
          const matchCurso = !filterCurso || entry.curso?.toLowerCase().includes(filterCurso.toLowerCase());
          const matchPeriodo = !filterPeriodo || entry.periodo?.toLowerCase().includes(filterPeriodo.toLowerCase());
          const matchSemestre = !filterSemestre || entry.semestre === filterSemestre;
          const matchTipo = !filterTipoCurso || entry.tipoCurso === filterTipoCurso;
          return matchCurso && matchPeriodo && matchSemestre && matchTipo;
        }).map((entry) => {
          const disciplinasList = entry.disciplinas || [];
          const isExpanded = expandedCards[entry.id];
          return (
            <motion.div
              id={`mapao-card-${entry.id}`}
              key={entry.id}
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              className={cn(
                "p-6 rounded-[2rem] border shadow-sm transition-all relative group flex flex-col gap-4 bg-white",
                entry.tipoCurso === "GRADUACAO"
                  ? "bg-white border-blue-100"
                  : "bg-white border-emerald-100",
              )}
            >
              <div className="flex justify-between items-start">
                <div className="flex flex-wrap gap-2">
                  <span
                    className={cn(
                      "px-2.5 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider",
                      entry.tipoCurso === "GRADUACAO"
                        ? "bg-blue-100 text-blue-600"
                        : "bg-emerald-100 text-emerald-600",
                    )}
                  >
                    {entry.tipoCurso}
                  </span>
                  <span className="px-2.5 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider bg-slate-100 text-slate-600">
                    {entry.modalidade}
                  </span>
                </div>
                <div className="flex space-x-1 shrink-0 bg-white/50 p-1 rounded-xl shadow-sm border border-slate-100/50 backdrop-blur-sm">
                  <button
                    onClick={() => handleShareCard(entry.id, entry.curso || "Curso")}
                    className="p-1.5 text-slate-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition-all"
                    title="Baixar como PDF"
                  >
                    <FileText size={14} />
                  </button>
                  {canEdit && (
                    <>
                      <button
                        onClick={() => {
                          setEditingEntry(entry);
                          setFormData({
                            ...entry,
                            semestre: entry.semestre || "",
                            disciplinas:
                              disciplinasList.length > 0
                                ? disciplinasList
                                : [{ ...defaultDisciplina }],
                          });
                          setShowModal(true);
                        }}
                        className="p-1.5 text-slate-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition-all"
                        title="Editar"
                      >
                        <Edit2 size={14} />
                      </button>
                      <button
                        onClick={() => handleDuplicate(entry)}
                        className="p-1.5 text-slate-400 hover:text-emerald-600 hover:bg-emerald-50 rounded-lg transition-all"
                        title="Duplicar"
                      >
                        <Copy size={14} />
                      </button>
                      <button
                        onClick={async () => {
                          if (window.confirm("Excluir?"))
                            await deleteDoc(
                              doc(db, COLLECTIONS.MAPAO_ACADEMICO, entry.id),
                            );
                        }}
                        className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-all"
                        title="Excluir"
                      >
                        <Trash2 size={14} />
                      </button>
                    </>
                  )}
                </div>
              </div>

              <div className="flex justify-between items-center gap-4 cursor-pointer" onClick={() => toggleExpand(entry.id)}>
                <div>
                  <h3 className="text-xl font-bold text-slate-900 leading-tight mb-1">
                    {entry.curso}
                  </h3>
                  <p className="text-xs text-slate-500 font-bold uppercase tracking-widest">
                    {entry.periodo} {entry.semestre ? ` - ${entry.semestre}` : ""}
                  </p>
                </div>
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    toggleExpand(entry.id);
                  }}
                  className="bg-slate-50 hover:bg-slate-100 p-2 rounded-full text-slate-500 transition-colors shrink-0"
                >
                  {isExpanded ? <ChevronUp size={20} /> : <ChevronDown size={20} />}
                </button>
              </div>

              {isExpanded && (
              <div className="flex-1 space-y-3 mt-2">
                {disciplinasList.map((disc, idx) => (
                  <div
                    key={idx}
                    className="bg-slate-50 p-4 rounded-2xl border border-slate-100 flex flex-col gap-2 relative overflow-hidden"
                  >
                    <div className="flex justify-between items-start gap-2">
                      <div>
                        <p className="text-[9px] font-bold text-slate-400 uppercase tracking-widest leading-none mb-1">
                          {disc.codDisc}
                        </p>
                        <p className="text-sm font-bold text-slate-800 leading-tight">
                          {disc.disciplina}
                        </p>
                      </div>
                      <span className={cn(
                        "px-2 py-1 text-[9px] font-bold uppercase tracking-wider rounded-lg shrink-0",
                        disc.tipoDisciplina === "PRESENCIAL" ? "bg-purple-100 text-purple-600" :
                        disc.tipoDisciplina === "TEAMS" || disc.tipoDisciplina === "ONLINE" ? "bg-blue-100 text-blue-600" :
                        "bg-orange-100 text-orange-600"
                      )}>
                        {disc.tipoDisciplina || "PRESENCIAL"}
                      </span>
                    </div>

                    <p className="text-xs text-slate-600 font-medium mt-1">
                      <span className="text-slate-400 font-normal">Prof:</span> {disc.professor || "-"}
                    </p>

                    <div className="flex flex-wrap gap-2 mt-2">
                      <div className="flex items-center space-x-1.5 text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-100 shadow-sm">
                        <Calendar size={12} className="text-blue-500" />
                        <span className="text-[10px] font-bold">
                          {disc.dia || "-"}
                        </span>
                      </div>
                      <div className="flex items-center space-x-1.5 text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-100 shadow-sm">
                        <Clock size={12} className="text-amber-500" />
                        <span className="text-[10px] font-bold">
                          {disc.horario || "-"}
                        </span>
                      </div>
                      <div className="flex items-center space-x-1.5 text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-100 shadow-sm">
                        <Users size={12} className="text-emerald-500" />
                        <span className="text-[10px] font-bold">
                          {disc.turma || "-"}

                        </span>
                      </div>
                    </div>

                    {disc.observacao && (
                      <div className="mt-3 text-xs text-slate-600 bg-white p-2.5 rounded-xl border border-slate-200 border-dashed">
                        {disc.observacao}
                      </div>
                    )}
                    {disc.linkAula && (
                      <a href={disc.linkAula} target="_blank" rel="noopener noreferrer" className="mt-2 flex items-center gap-1.5 text-xs font-bold text-blue-600 hover:text-blue-700 transition-colors w-fit bg-blue-50 px-3 py-1.5 rounded-lg">
                        <ExternalLink size={14} /> Link da Aula
                      </a>
                    )}
                  </div>
                ))}
                {disciplinasList.length === 0 && (
                  <div className="bg-slate-50 border border-slate-100 border-dashed rounded-2xl py-8 flex flex-col items-center justify-center text-slate-400">
                    <GraduationCap size={24} className="mb-2 opacity-50" />
                    <p className="text-xs italic">Nenhuma disciplina cadastrada.</p>
                  </div>
                )}
              </div>
              )}
            </motion.div>
          );
        })}
      </div>

      {showModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <motion.div
            initial={{ opacity: 0, scale: 0.95 }}
            animate={{ opacity: 1, scale: 1 }}
            className="bg-white rounded-[2.5rem] shadow-2xl max-w-3xl w-full p-8 overflow-y-auto max-h-[90vh] custom-scrollbar"
          >
            <div className="flex justify-between items-center mb-6 sticky top-0 bg-white py-2 z-10 border-b border-slate-100">
              <h3 className="text-2xl font-bold text-slate-900">
                {editingEntry ? "Editar Curso" : "Novo Cadastro AcadÃªmico"}
              </h3>
              <button
                type="button"
                onClick={() => setShowModal(false)}
                className="p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400"
              >
                <X size={24} />
              </button>
            </div>

            <form onSubmit={handleSave} className="space-y-8">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6 pb-6 border-b border-slate-100">
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    PerÃ­odo
                  </label>
                  <input
                    type="text"
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.periodo || ""}
                    onChange={(e) =>
                      setFormData({ ...formData, periodo: e.target.value })
                    }
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Semestre
                  </label>
                  <select
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.semestre || ""}
                    onChange={(e) =>
                      setFormData({ ...formData, semestre: e.target.value })
                    }
                    required
                  >
                    <option value="">Selecione...</option>
                    <option value="1Âº">1Âº</option>
                    <option value="2Âº">2Âº</option>
                    <option value="3Âº">3Âº</option>
                    <option value="4Âº">4Âº</option>
                    <option value="5Âº">5Âº</option>
                    <option value="6Âº">6Âº</option>
                    <option value="7Âº">7Âº</option>
                    <option value="8Âº">8Âº</option>
                    <option value="9Âº">9Âº</option>
                    <option value="10Âº">10Âº</option>
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Tipo de Curso
                  </label>
                  <select
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.tipoCurso}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        tipoCurso: e.target.value as any,
                      })
                    }
                    required
                  >
                    <option value="GRADUACAO">GRADUAÃ‡ÃƒO</option>
                    <option value="TECNICO">TÃ‰CNICO</option>
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Modalidade
                  </label>
                  <select
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.modalidade}
                    onChange={(e) =>
                      setFormData({ ...formData, modalidade: e.target.value })
                    }
                    required
                  >
                    <option value="Presencial">Presencial</option>
                    <option value="EAD">EAD</option>
                    <option value="Semipresencial">Semipresencial</option>
                  </select>
                </div>

                <div className="md:col-span-2">
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Nome do Curso
                  </label>
                  <input
                    type="text"
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.curso || ""}
                    onChange={(e) =>
                      setFormData({ ...formData, curso: e.target.value })
                    }
                    required
                  />
                </div>
              </div>

              <div>
                <div className="flex justify-between items-center mb-4">
                  <h4 className="font-bold text-slate-800 text-lg">
                    Disciplinas do Curso
                  </h4>
                  {(formData.disciplinas?.length || 0) < 7 && (
                    <button
                      type="button"
                      onClick={handleAddDisciplina}
                      className="text-sm flex items-center gap-1 text-blue-600 hover:text-blue-700 font-bold bg-blue-50 px-3 py-1.5 rounded-xl"
                    >
                      <Plus size={16} /> Adicionar (
                      {formData.disciplinas?.length || 0}/7)
                    </button>
                  )}
                </div>

                <div className="space-y-4">
                  {formData.disciplinas?.map((disc, idx) => (
                    <div
                      key={idx}
                      className="bg-slate-50 border border-slate-200 p-5 rounded-2xl relative"
                    >
                      {formData.disciplinas &&
                        formData.disciplinas.length > 1 && (
                          <button
                            type="button"
                            onClick={() => handleRemoveDisciplina(idx)}
                            className="absolute top-4 right-4 text-rose-400 hover:text-rose-600 hover:bg-rose-50 p-1.5 rounded-lg transition-colors"
                          >
                            <Trash2 size={16} />
                          </button>
                        )}
                      <h5 className="text-xs font-bold uppercase text-slate-400 mb-4">
                        Disciplina {idx + 1}
                      </h5>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            CÃ³digo
                          </label>
                          <input
                            type="text"
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500"
                            value={disc.codDisc}
                            onChange={(e) =>
                              handleChangeDisciplina(
                                idx,
                                "codDisc",
                                e.target.value,
                              )
                            }
                            required
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            Disciplina
                          </label>
                          <input
                            type="text"
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500"
                            value={disc.disciplina}
                            onChange={(e) =>
                              handleChangeDisciplina(
                                idx,
                                "disciplina",
                                e.target.value,
                              )
                            }
                            required
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            Dia da Semana
                          </label>
                          <select
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500"
                            value={disc.dia}
                            onChange={(e) =>
                              handleChangeDisciplina(idx, "dia", e.target.value)
                            }
                            required
                          >
                            {[
                              "Segunda-feira",
                              "TerÃ§a-feira",
                              "Quarta-feira",
                              "Quinta-feira",
                              "Sexta-feira",
                              "SÃ¡bado",
                              "Virtual",
                            ].map((d) => (
                              <option key={d} value={d}>
                                {d}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            HorÃ¡rio{" "}
                            {disc.dia === "Virtual" ? "(NÃ£o se aplica)" : ""}
                          </label>
                          <input
                            type="text"
                            placeholder={
                              disc.dia === "Virtual"
                                ? "Virtual"
                                : "Ex: 19:00 - 22:00"
                            }
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500 disabled:opacity-50 disabled:bg-slate-100"
                            value={disc.horario}
                            onChange={(e) =>
                              handleChangeDisciplina(
                                idx,
                                "horario",
                                e.target.value,
                              )
                            }
                            required={disc.dia !== "Virtual"}
                            disabled={disc.dia === "Virtual"}
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            Turma
                          </label>
                          <input
                            type="text"
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500"
                            value={disc.turma}
                            onChange={(e) =>
                              handleChangeDisciplina(
                                idx,
                                "turma",
                                e.target.value,
                              )
                            }
                            required
                          />
                        </div>

                        <div>
                          <label className="block text-xs font-bold text-slate-500 mb-1">
                            Tipo Disciplina
                          </label>
                          <select
                            className="w-full px-3 py-2.5 rounded-xl border border-slate-200 outline-none text-sm font-bold text-slate-700 focus:ring-2 focus:ring-blue-500"
                            value={disc.tipoDisciplina}
                            onChange={(e) =>
                              handleChangeDisciplina(
                                idx,
                                "tipoDisciplina",
                                e.target.value,
                              )
                            }
                            required
                          >
                            <option value="PRESENCIAL">Presencial</option>
                            <option value="ONLINE">Online</option>
                            <option value="TEAMS">Teams</option>
                          </select>
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="flex space-x-4 pt-4 sticky bottom-0 bg-white py-4 border-t border-slate-100 z-10">
                <button
                  type="submit"
                  className="flex-1 bg-blue-600 text-white font-bold py-4 rounded-2xl shadow-lg shadow-blue-100 hover:bg-blue-700 transition-all"
                >
                  {editingEntry ? "Salvar AlteraÃ§Ãµes" : "Cadastrar"}
                </button>
                <button
                  type="button"
                  onClick={() => setShowModal(false)}
                  className="px-8 bg-slate-100 text-slate-600 font-bold py-4 rounded-2xl hover:bg-slate-200 transition-all border border-slate-200"
                >
                  Cancelar
                </button>
              </div>
            </form>
          </motion.div>
        </div>
      )}
    </div>
  );
}

function BasesDisparoView({
  bases,
  onToast,
}: {
  bases: BaseDisparoEntry[];
  onToast: (m: string, t?: "success" | "error") => void;
}) {
  const [showModal, setShowModal] = useState(false);
  const [filterDate, setFilterDate] = useState(
    new Date().toISOString().split("T")[0],
  );
  const [formData, setFormData] = useState<Partial<BaseDisparoEntry>>({
    data: new Date().toISOString().split("T")[0],
    totalDisparos: 0,
    positivos: 0,
    negativos: 0,
  });

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await addDoc(collection(db, COLLECTIONS.BASES_DISPARO), {
        ...formData,
        createdAt: serverTimestamp(),
      });
      onToast("Base registrada!");
      setShowModal(false);
      setFormData({
        data: new Date().toISOString().split("T")[0],
        totalDisparos: 0,
        positivos: 0,
        negativos: 0,
      });
    } catch (err: any) {
      onToast("Erro ao registrar.", "error");
    }
  };

  const filteredBases = bases.filter((b) => b.data === filterDate);

  const totalDisparos = filteredBases.reduce(
    (acc, b) => acc + b.totalDisparos,
    0,
  );
  const totalPositivos = filteredBases.reduce((acc, b) => acc + b.positivos, 0);
  const totalNegativos = filteredBases.reduce((acc, b) => acc + b.negativos, 0);

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
        <div>
          <h2 className="text-2xl font-bold text-slate-800 tracking-tight">
            Bases de Disparo
          </h2>
          <p className="text-sm text-slate-500">
            MÃ©tricas diÃ¡rias de disparos e conversÃ£o
          </p>
        </div>
        <div className="flex items-center space-x-4">
          <input
            type="date"
            className="px-4 py-2.5 rounded-2xl border border-slate-200 text-sm font-bold text-slate-700"
            value={filterDate}
            onChange={(e) => setFilterDate(e.target.value)}
          />
          <button
            onClick={() => setShowModal(true)}
            className="bg-blue-600 text-white px-6 py-2.5 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 flex items-center space-x-2"
          >
            <Plus size={20} />
            <span>Registrar Base</span>
          </button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm">
          <p className="text-xs font-bold text-slate-400 uppercase mb-1">
            Total de Disparos
          </p>
          <p className="text-3xl font-black text-blue-600">{totalDisparos}</p>
        </div>
        <div className="bg-emerald-50 p-6 rounded-3xl border border-emerald-100 shadow-sm">
          <p className="text-xs font-bold text-emerald-500 uppercase mb-1">
            Total Positivos
          </p>
          <p className="text-3xl font-black text-emerald-600">
            {totalPositivos}
          </p>
          <p className="text-xs font-bold text-emerald-500 mt-2">
            Taxa:{" "}
            {totalDisparos > 0
              ? ((totalPositivos / totalDisparos) * 100).toFixed(1)
              : 0}
            %
          </p>
        </div>
        <div className="bg-rose-50 p-6 rounded-3xl border border-rose-100 shadow-sm">
          <p className="text-xs font-bold text-rose-500 uppercase mb-1">
            Total Negativos
          </p>
          <p className="text-3xl font-black text-rose-600">{totalNegativos}</p>
        </div>
      </div>

      <div className="bg-white rounded-3xl shadow-sm border border-slate-100 overflow-hidden">
        <div className="p-6 border-b border-slate-100">
          <h3 className="text-xl font-bold text-slate-900">Listagem DiÃ¡ria</h3>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs">
            <thead>
              <tr className="bg-slate-50 text-slate-500 font-bold uppercase tracking-wider">
                <th className="px-6 py-4">Nome da Base</th>
                <th className="px-6 py-4">Total Disparos</th>
                <th className="px-6 py-4">Positivos</th>
                <th className="px-6 py-4">Negativos</th>
                <th className="px-6 py-4">ConversÃ£o</th>
                <th className="px-6 py-4">AÃ§Ã£o</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-sm">
              {filteredBases.map((b) => (
                <tr key={b.id} className="hover:bg-slate-50 transition-colors">
                  <td className="px-6 py-4 font-bold text-slate-900">
                    {b.nomeBase}
                  </td>
                  <td className="px-6 py-4 font-bold text-blue-600">
                    {b.totalDisparos}
                  </td>
                  <td className="px-6 py-4 font-bold text-emerald-600">
                    {b.positivos}
                  </td>
                  <td className="px-6 py-4 font-bold text-rose-600">
                    {b.negativos}
                  </td>
                  <td className="px-6 py-4 font-bold text-slate-700">
                    {b.totalDisparos > 0
                      ? ((b.positivos / b.totalDisparos) * 100).toFixed(1)
                      : 0}
                    %
                  </td>
                  <td className="px-6 py-4">
                    <button
                      onClick={async () => {
                        if (window.confirm("Excluir?"))
                          await deleteDoc(
                            doc(db, COLLECTIONS.BASES_DISPARO, b.id),
                          );
                      }}
                      className="text-rose-500 hover:bg-rose-100 p-2 rounded-xl transition-all"
                    >
                      <Trash2 size={18} />
                    </button>
                  </td>
                </tr>
              ))}
              {filteredBases.length === 0 && (
                <tr>
                  <td
                    colSpan={6}
                    className="px-6 py-12 text-center text-slate-400 italic"
                  >
                    Nenhum registro para esta data.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {showModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <motion.div
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="bg-white rounded-[2.5rem] shadow-2xl max-w-lg w-full p-8"
          >
            <div className="flex justify-between items-center mb-8">
              <h3 className="text-2xl font-bold text-slate-900">
                Registrar MÃ©tricas da Base
              </h3>
              <button
                onClick={() => setShowModal(false)}
                className="p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400"
              >
                <X size={24} />
              </button>
            </div>

            <form onSubmit={handleSave} className="space-y-6">
              <div>
                <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                  Data do Disparo
                </label>
                <input
                  type="date"
                  className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                  value={formData.data}
                  onChange={(e) =>
                    setFormData({ ...formData, data: e.target.value })
                  }
                  required
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                  Nome da Base
                </label>
                <input
                  type="text"
                  className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                  value={formData.nomeBase}
                  onChange={(e) =>
                    setFormData({ ...formData, nomeBase: e.target.value })
                  }
                  required
                />
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Total
                  </label>
                  <input
                    type="number"
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.totalDisparos}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        totalDisparos: Number(e.target.value),
                      })
                    }
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Positivos
                  </label>
                  <input
                    type="number"
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.positivos}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        positivos: Number(e.target.value),
                      })
                    }
                    required
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-2 uppercase">
                    Negativos
                  </label>
                  <input
                    type="number"
                    className="w-full px-4 py-3 rounded-2xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none font-bold text-slate-700"
                    value={formData.negativos}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        negativos: Number(e.target.value),
                      })
                    }
                    required
                  />
                </div>
              </div>

              <div className="flex space-x-4 pt-4">
                <button
                  type="submit"
                  className="flex-1 bg-blue-600 text-white font-bold py-4 rounded-2xl shadow-lg shadow-blue-100 hover:bg-blue-700 transition-all"
                >
                  Registrar
                </button>
                <button
                  type="button"
                  onClick={() => setShowModal(false)}
                  className="px-8 bg-slate-100 text-slate-600 font-bold py-4 rounded-2xl hover:bg-slate-200 transition-all"
                >
                  Cancelar
                </button>
              </div>
            </form>
          </motion.div>
        </div>
      )}
    </div>
  );
}

const StatCard = ({
  title,
  value,
  icon: Icon,
  color,
  trend,
}: {
  title: string;
  value: string | number;
  icon: any;
  color: string;
  trend?: string;
}) => (
  <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 flex items-center justify-between">
    <div>
      <p className="text-sm font-semibold text-slate-500 uppercase tracking-wider mb-1">
        {title}
      </p>
      <p className="text-3xl font-bold text-slate-900">{value}</p>
      {trend && (
        <p className="text-xs text-emerald-600 font-medium mt-1 flex items-center">
          <TrendingUp size={12} className="mr-1" /> {trend}
        </p>
      )}
    </div>
    <div className={cn("p-4 rounded-2xl", color)}>
      <Icon size={24} className="text-white" />
    </div>
  </div>
);

// --- Main App ---

function CampanhasView({
  campanhas,
  onToast,
}: {
  campanhas: Campanha[];
  onToast: (m: string, t?: "success" | "error") => void;
}) {
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isDetailModalOpen, setIsDetailModalOpen] = useState(false);
  const [editingCampanha, setEditingCampanha] = useState<Campanha | null>(null);
  const [selectedCampanha, setSelectedCampanha] = useState<Campanha | null>(
    null,
  );
  const [searchTerm, setSearchTerm] = useState("");
  const [statusFilter, setStatusFilter] = useState("");
  const [startDateFilter, setStartDateFilter] = useState("");
  const [endDateFilter, setEndDateFilter] = useState("");

  const getEffectiveStatus = (camp: Campanha) => {
    const today = new Date().toISOString().split("T")[0];
    if (today < camp.dataInicio) return "Pendente";
    if (today > camp.dataFim) return "Finalizada";
    return "Ativa";
  };

  const filteredCampanhas = useMemo(() => {
    return campanhas.filter((camp) => {
      const effectiveStatus = getEffectiveStatus(camp);
      const matchesSearch = camp.nome
        .toLowerCase()
        .includes(searchTerm.toLowerCase());
      const matchesStatus = !statusFilter || effectiveStatus === statusFilter;

      let matchesDate = true;
      if (startDateFilter && endDateFilter) {
        matchesDate =
          camp.dataInicio <= endDateFilter && camp.dataFim >= startDateFilter;
      } else if (startDateFilter) {
        matchesDate = camp.dataFim >= startDateFilter;
      } else if (endDateFilter) {
        matchesDate = camp.dataInicio <= endDateFilter;
      }
      return matchesSearch && matchesStatus && matchesDate;
    });
  }, [campanhas, searchTerm, statusFilter, startDateFilter, endDateFilter]);

  const handleSave = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const payload = {
      nome: formData.get("nome") as string,
      dataInicio: formData.get("dataInicio") as string,
      dataFim: formData.get("dataFim") as string,
      objetivo: formData.get("objetivo") as string,
      updatedAt: serverTimestamp(),
    };

    const isDuplicate = campanhas.some(
      (c) =>
        c.nome.toLowerCase() === payload.nome.toLowerCase() &&
        c.id !== editingCampanha?.id,
    );
    if (isDuplicate) {
      onToast("JÃ¡ existe uma campanha com este nome.", "error");
      return;
    }

    try {
      if (editingCampanha) {
        await updateDoc(
          doc(db, COLLECTIONS.CAMPANHAS, editingCampanha.id),
          payload,
        );
        onToast("Campanha atualizada!");
      } else {
        await addDoc(collection(db, COLLECTIONS.CAMPANHAS), {
          ...payload,
          createdAt: serverTimestamp(),
        });
        onToast("Campanha criada!");
      }
      setIsModalOpen(false);
      setEditingCampanha(null);
    } catch (err: any) {
      handleFirestoreError(err, OperationType.WRITE, COLLECTIONS.CAMPANHAS);
      onToast("Erro ao salvar campanha.", "error");
    }
  };

  const handleExport = () => {
    const data = filteredCampanhas.map((c) => ({
      Nome: c.nome,
      "Data InÃ­cio": c.dataInicio,
      "Data Fim": c.dataFim,
      Status: c.status,
      Objetivo: c.objetivo,
    }));
    exportToExcel(data, "Campanhas");
  };

  const handleImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      try {
        const getVal = (row: any, ...keys: string[]) => {
          const rowKeys = Object.keys(row);
          for (const key of keys) {
            const foundKey = rowKeys.find(
              (k) => k.toLowerCase() === key.toLowerCase(),
            );
            if (foundKey && row[foundKey] !== undefined) return row[foundKey];
          }
          return undefined;
        };

        const batch = data.map((item) => {
          const rawStatus = String(getVal(item, "Status", "status") || "")
            .trim()
            .toLowerCase();
          const finalStatus =
            rawStatus === "ativa"
              ? "Ativa"
              : rawStatus === "inativa"
                ? "Inativa"
                : rawStatus === "pendente"
                  ? "Pendente"
                  : "Ativa";

          return {
            nome: String(getVal(item, "Nome", "nome") || "").trim(),
            dataInicio: String(
              getVal(item, "Data InÃ­cio", "dataInicio", "data_inicio") || "",
            ).trim(),
            dataFim: String(
              getVal(item, "Data Fim", "dataFim", "data_fim") || "",
            ).trim(),
            status: finalStatus,
            objetivo: String(getVal(item, "Objetivo", "objetivo") || "").trim(),
            createdAt: serverTimestamp(),
          };
        });

        let imported = 0;
        let skipped = 0;
        const inserted = new Set();
        for (const entry of batch) {
          if (!entry.nome) continue;
          const isDup =
            campanhas.some(
              (c) => c.nome.trim().toLowerCase() === entry.nome.toLowerCase(),
            ) ||
            Array.from(inserted).some(
              (name: any) =>
                String(name).toLowerCase() === entry.nome.toLowerCase(),
            );
          if (!isDup) {
            await addDoc(collection(db, COLLECTIONS.CAMPANHAS), entry);
            inserted.add(entry.nome);
            imported++;
          } else {
            skipped++;
          }
        }
        onToast(
          `${imported} campanhas importadas! ${skipped > 0 ? `${skipped} ignoradas.` : ""}`,
        );
      } catch (err: any) {
        onToast("Erro ao importar campanhas.", "error");
      }
    });
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold text-slate-800">Campanhas</h2>
        <div className="flex space-x-2">
          <button
            onClick={() => {
              setEditingCampanha(null);
              setIsModalOpen(true);
            }}
            className="bg-blue-600 text-white px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-700 transition-all shadow-lg shadow-blue-200"
          >
            <Plus size={20} />
            <span>Nova Campanha</span>
          </button>
          <label className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold cursor-pointer">
            <Upload size={18} />
            <span>Importar</span>
            <input
              type="file"
              accept=".xlsx, .xls"
              onChange={handleImport}
              className="hidden"
            />
          </label>
          <button
            onClick={handleExport}
            className="bg-slate-100 text-slate-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-200 transition-all text-sm font-bold"
          >
            <Download size={18} />
            <span>Exportar</span>
          </button>
        </div>
      </div>

      <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100 flex flex-wrap gap-4 items-center">
        <div className="relative flex-1 min-w-[200px]">
          <Search
            className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"
            size={18}
          />
          <input
            type="text"
            placeholder="Buscar por nome..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none transition-all text-sm"
          />
        </div>
        <select
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value)}
          className="px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none text-sm"
        >
          <option value="">Todos os Status</option>
          <option value="Ativa">Ativa</option>
          <option value="Pendente">Pendente</option>
          <option value="Finalizada">Finalizada</option>
        </select>
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-xs font-bold text-slate-400 uppercase tracking-wider">
            PerÃ­odo:
          </span>
          <input
            type="date"
            value={startDateFilter}
            onChange={(e) => setStartDateFilter(e.target.value)}
            className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none text-sm font-semibold text-slate-600"
            title="Data de InÃ­cio"
          />
          <span className="text-slate-400 text-xs font-bold">atÃ©</span>
          <input
            type="date"
            value={endDateFilter}
            onChange={(e) => setEndDateFilter(e.target.value)}
            className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none text-sm font-semibold text-slate-600"
            title="Data de Fim"
          />
          {(startDateFilter || endDateFilter) && (
            <button
              onClick={() => {
                setStartDateFilter("");
                setEndDateFilter("");
              }}
              className="text-xs font-bold text-red-500 hover:text-red-700 hover:underline transition-all cursor-pointer px-2"
            >
              Limpar
            </button>
          )}
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        {filteredCampanhas.map((camp) => {
          const effectiveStatus = getEffectiveStatus(camp);
          return (
            <div
              key={camp.id}
              className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100 flex flex-col justify-between cursor-pointer hover:shadow-md transition-all"
              onClick={() => {
                setSelectedCampanha(camp);
                setIsDetailModalOpen(true);
              }}
            >
              <div>
                <div className="flex justify-between items-start mb-4">
                  <h3 className="text-lg font-bold text-slate-900">
                    {camp.nome}
                  </h3>
                  <span
                    className={cn(
                      "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                      effectiveStatus === "Ativa"
                        ? "bg-emerald-100 text-emerald-600"
                        : effectiveStatus === "Pendente"
                          ? "bg-blue-100 text-blue-600"
                          : "bg-slate-100 text-slate-600",
                    )}
                  >
                    {effectiveStatus}
                  </span>
                </div>
                <p className="text-sm text-slate-500 mb-4 line-clamp-2">
                  {camp.objetivo}
                </p>
                <div className="flex items-center space-x-4 text-xs text-slate-400">
                  <div className="flex items-center space-x-1">
                    <Calendar size={14} />
                    <span>
                      {camp.dataInicio} - {camp.dataFim}
                    </span>
                  </div>
                </div>
              </div>
            </div>
          );
        })}
        {filteredCampanhas.length === 0 && (
          <div className="col-span-full py-12 text-center text-slate-400 italic">
            Nenhuma campanha encontrada.
          </div>
        )}
      </div>

      <AnimatePresence>
        {isDetailModalOpen && selectedCampanha && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white p-8 rounded-3xl shadow-xl w-full max-w-lg space-y-6"
            >
              <h2 className="text-2xl font-bold text-slate-900">
                {selectedCampanha.nome}
              </h2>
              <div className="space-y-4">
                <div>
                  <p className="text-xs font-bold text-slate-500 uppercase">
                    PerÃ­odo
                  </p>
                  <p className="text-sm text-slate-700">
                    {selectedCampanha.dataInicio} - {selectedCampanha.dataFim}
                  </p>
                </div>
                <div>
                  <p className="text-xs font-bold text-slate-500 uppercase">
                    Objetivo
                  </p>
                  <p className="text-sm text-slate-700">
                    {selectedCampanha.objetivo}
                  </p>
                </div>
              </div>
              <div className="flex space-x-4 pt-4">
                <button
                  onClick={() => setIsDetailModalOpen(false)}
                  className="flex-1 py-3 bg-slate-100 text-slate-600 rounded-xl font-bold hover:bg-slate-200 transition-all"
                >
                  Fechar
                </button>
                <button
                  onClick={() => {
                    setEditingCampanha(selectedCampanha);
                    setIsDetailModalOpen(false);
                    setIsModalOpen(true);
                  }}
                  className="flex-1 py-3 bg-blue-600 text-white rounded-xl font-bold hover:bg-blue-700 transition-all"
                >
                  Editar Campanha
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {isModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-3xl shadow-xl w-full max-w-md overflow-hidden"
            >
              <div className="p-6 border-b border-slate-100 flex justify-between items-center">
                <h3 className="text-xl font-bold text-slate-900">
                  {editingCampanha ? "Editar Campanha" : "Nova Campanha"}
                </h3>
                <button
                  onClick={() => setIsModalOpen(false)}
                  className="text-slate-400 hover:text-slate-600"
                >
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleSave} className="p-6 space-y-4">
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Nome da Campanha
                  </label>
                  <input
                    name="nome"
                    defaultValue={editingCampanha?.nome}
                    required
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-bold text-slate-700 mb-1">
                      InÃ­cio
                    </label>
                    <input
                      type="date"
                      name="dataInicio"
                      defaultValue={editingCampanha?.dataInicio}
                      required
                      className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-bold text-slate-700 mb-1">
                      Fim
                    </label>
                    <input
                      type="date"
                      name="dataFim"
                      defaultValue={editingCampanha?.dataFim}
                      required
                      className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Status
                  </label>
                  <select
                    name="status"
                    defaultValue={editingCampanha?.status || "Ativa"}
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                  >
                    <option value="Ativa">Ativa</option>
                    <option value="Pausada">Pausada</option>
                    <option value="Finalizada">Finalizada</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Objetivo
                  </label>
                  <textarea
                    name="objetivo"
                    defaultValue={editingCampanha?.objetivo}
                    rows={3}
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <button
                  type="submit"
                  className="w-full bg-blue-600 text-white py-3 rounded-xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-200"
                >
                  {editingCampanha ? "Salvar AlteraÃ§Ãµes" : "Criar Campanha"}
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

function FiesProuniView({
  data,
  vagas = [],
  onToast,
  profile,
  whatsappMessages,
  periodos,
  botConfig,
  onSendBot,
  onMassSendBot,
}: {
  data: FiesProuniEntry[];
  vagas?: FiesProuniVaga[];
  onToast: (m: string, t?: "success" | "error") => void;
  profile: UserProfile;
  whatsappMessages: WhatsAppMessage[];
  periodos: PeriodoCaptacao[];
  botConfig: BotConfig;
  onSendBot: (tel: string, msg: string, contactName?: string) => void;
  onMassSendBot: (
    messages: { telefone: string; message: string; nome?: string }[],
  ) => void;
}) {
  const [activeTab, setActiveTab] = useState<"lista" | "informacoes">(
    "informacoes",
  );
  const [searchTerm, setSearchTerm] = useState("");
  const [periodoFilter, setPeriodoFilter] = useState("");
  const [tipoFilter, setTipoFilter] = useState("");
  const [listaFilter, setListaFilter] = useState("");
  const [statusFilter, setStatusFilter] = useState("");
  const [bolsaFilter, setBolsaFilter] = useState("");
  const [cursoFilter, setCursoFilter] = useState("");
  const [situacaoFilter, setSituacaoFilter] = useState("");
  const [vagasPeriodoFilter, setVagasPeriodoFilter] = useState("");
  const [vagasMetodologiaFilter, setVagasMetodologiaFilter] = useState("");
  const [vagasBolsaFilter, setVagasBolsaFilter] = useState("");
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingEntry, setEditingEntry] = useState<FiesProuniEntry | null>(
    null,
  );
  const [isVagaModalOpen, setIsVagaModalOpen] = useState(false);
  const [editingVaga, setEditingVaga] = useState<FiesProuniVaga | null>(null);
  const [cpfInput, setCpfInput] = useState("");

  const isAdmin = true;

  useEffect(() => {
    if (editingEntry) {
      setCpfInput(formatCPF(editingEntry.cpf));
    } else {
      setCpfInput("");
    }
  }, [editingEntry, isModalOpen]);

  const filteredData = data.filter((item) => {
    // Restrict visibility to entries from the same unit, unless admin/gestor
    if (
      profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
      profile.role !== ROLES.GESTOR_COMERCIAL &&
      profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
      profile.role !== ROLES.SSA
    ) {
      if (profile.unidade && item.unidade && item.unidade !== profile.unidade) {
        return false;
      }
    }

    const matchesSearch =
      (item.nome || "").toLowerCase().includes(searchTerm.toLowerCase()) ||
      (item.cpf || "").includes(searchTerm) ||
      (item.curso || "").toLowerCase().includes(searchTerm.toLowerCase()) ||
      (item.lista &&
        item.lista.toLowerCase().includes(searchTerm.toLowerCase())) ||
      (item.responsavelEntrevista &&
        item.responsavelEntrevista
          .toLowerCase()
          .includes(searchTerm.toLowerCase())) ||
      (item.status &&
        item.status.toLowerCase().includes(searchTerm.toLowerCase()));
    const matchesPeriodo = !periodoFilter || item.periodo === periodoFilter;
    const matchesTipo = !tipoFilter || item.tipo === tipoFilter;
    const matchesLista = !listaFilter || item.lista === listaFilter;
    const matchesStatus = !statusFilter || item.status === statusFilter;
    const matchesBolsa = !bolsaFilter || item.bolsa === bolsaFilter;
    const matchesCurso = !cursoFilter || item.curso === cursoFilter;
    const matchesSituacao = !situacaoFilter || item.situacao === situacaoFilter;
    return (
      matchesSearch &&
      matchesPeriodo &&
      matchesTipo &&
      matchesLista &&
      matchesStatus &&
      matchesBolsa &&
      matchesCurso &&
      matchesSituacao
    );
  });

  const uniqueListas = Array.from(
    new Set(data.map((i) => i.lista).filter(Boolean)),
  ).sort();
  const uniqueStatuses = Array.from(
    new Set(data.map((i) => i.status).filter(Boolean)),
  ).sort();
  const uniquePeriodos = Array.from(
    new Set(data.map((i) => i.periodo).filter(Boolean)),
  ).sort();
  const uniqueCursos = Array.from(
    new Set(data.map((i) => i.curso).filter(Boolean)),
  ).sort();
  const uniqueSituacoes = Array.from(
    new Set(data.map((i) => i.situacao).filter(Boolean)),
  ).sort();

  const stats = {
    total: filteredData.length,
    pendentes: filteredData.filter((i) => i.docsEntreguesStatus === "Pendente")
      .length,
    parcial: filteredData.filter((i) => i.docsEntreguesStatus === "Parcial")
      .length,
    entregaram: filteredData.filter((i) => i.docsEntreguesStatus === "Sim")
      .length,
    comInscricao: filteredData.filter((i) => i.inscricaoSales).length,
    comMatricula: filteredData.filter((i) => i.numeroMatricula).length,
    emAnalise: filteredData.filter((i) => i.digitalizaStatus === "Em AnÃ¡lise")
      .length,
    concluido: filteredData.filter((i) => i.digitalizaStatus === "ConcluÃ­do")
      .length,
  };

  const safeVagas = Array.isArray(vagas) ? vagas : [];

  const filteredVagas = safeVagas.filter((item) => {
    if (
      profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
      profile.role !== ROLES.GESTOR_COMERCIAL &&
      profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
      profile.role !== ROLES.SSA
    ) {
      if (profile.unidade && item.unidade && item.unidade !== profile.unidade) {
        return false;
      }
    }
    const matchesPeriodo =
      !vagasPeriodoFilter || item.periodo === vagasPeriodoFilter;
    const matchesMetodologia =
      !vagasMetodologiaFilter || item.metodologia === vagasMetodologiaFilter;
    const matchesBolsa = !vagasBolsaFilter || item.bolsa === vagasBolsaFilter;

    return matchesPeriodo && matchesMetodologia && matchesBolsa;
  });

  const uniqueMetodologias = Array.from(
    new Set(safeVagas.map((i) => i.metodologia).filter(Boolean)),
  ).sort();

  const vagasStats = {
    totalVagas: filteredVagas.reduce(
      (acc, curr) => acc + (Number(curr?.vagas) || 0),
      0,
    ),
    total100: filteredVagas
      .filter((v) => v?.bolsa === "100%")
      .reduce((acc, curr) => acc + (Number(curr?.vagas) || 0), 0),
    total50: filteredVagas
      .filter((v) => v?.bolsa === "50%")
      .reduce((acc, curr) => acc + (Number(curr?.vagas) || 0), 0),
  };

  const handleSaveVaga = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const payload = {
      periodo: formData.get("periodo") as string,
      codCurso: formData.get("codCurso") as string,
      curso: formData.get("curso") as string,
      turno: formData.get("turno") as string,
      metodologia: formData.get("metodologia") as string,
      bolsa: formData.get("bolsa") as "50%" | "100%",
      vagas: parseInt(formData.get("vagas") as string, 10) || 0,
      unidade: (formData.get("unidade") as string) || "",
    };

    try {
      if (editingVaga) {
        await updateDoc(
          doc(db, COLLECTIONS.FIES_PROUNI_VAGAS, editingVaga.id),
          {
            ...payload,
            updatedAt: serverTimestamp(),
          },
        );
        onToast("Vaga atualizada com sucesso!", "success");
      } else {
        await addDoc(collection(db, COLLECTIONS.FIES_PROUNI_VAGAS), {
          ...payload,
          createdAt: serverTimestamp(),
        });
        onToast("Vaga cadastrada com sucesso!", "success");
      }
      setIsVagaModalOpen(false);
      setEditingVaga(null);
    } catch (err) {
      handleFirestoreError(
        err,
        editingVaga ? OperationType.UPDATE : OperationType.CREATE,
        COLLECTIONS.FIES_PROUNI_VAGAS,
      );
    }
  };

  const handleDeleteVaga = async (id: string) => {
    if (!window.confirm("Deseja realmente excluir esta vaga?")) return;
    try {
      await deleteDoc(doc(db, COLLECTIONS.FIES_PROUNI_VAGAS, id));
      onToast("Vaga excluÃ­da com sucesso!");
    } catch (err) {
      handleFirestoreError(
        err,
        OperationType.DELETE,
        COLLECTIONS.FIES_PROUNI_VAGAS,
      );
    }
  };

  const handleSave = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const cpf = formData.get("cpf") as string;

    if (!validateCPF(cpf)) {
      onToast("CPF invÃ¡lido. Por favor, verifique os 11 dÃ­gitos.", "error");
      return;
    }

    const cleanCpf = cpf.replace(/\D/g, "");
    const isDuplicate = data.some(
      (item) => item.cpf === cleanCpf && item.id !== editingEntry?.id,
    );
    if (isDuplicate) {
      onToast("Este CPF jÃ¡ estÃ¡ cadastrado no FIES/Prouni.", "error");
      return;
    }

    const payload = {
      nome: formData.get("nome") as string,
      cpf: cpf.replace(/\D/g, ""), // Store only digits
      telefone: formData.get("telefone") as string,
      email: formData.get("email") as string,
      endereco: formData.get("endereco") as string,
      status: formData.get("status") as string,
      tipo: formData.get("tipo") as "FIES" | "PROUNI",
      bolsa: formData.get("bolsa") as "PARCIAL" | "INTEGRAL",
      situacao: formData.get("situacao") as "Candidato" | "Aluno (mesmo curso)" | "Aluno (outro curso)",
      cotaPPI: formData.get("cotaPPI") as "Sim" | "NÃ£o",
      metodologia: formData.get("metodologia") as string,
      curso: formData.get("curso") as string,
      inscricaoSales: formData.get("inscricaoSales") as string,
      numeroMatricula: formData.get("numeroMatricula") as string,
      tcbAssinado: formData.get("tcbAssinado") === "on",
      digitalizaStatus: formData.get("digitalizaStatus") as any,
      docsEntreguesStatus: formData.get("docsEntreguesStatus") as any,
      sisprouniStatus: formData.get("sisprouniStatus") as any,
      responsavelEntrevista: formData.get("responsavelEntrevista") as string,
      dataEntrevista: formData.get("dataEntrevista") as string,
      observacao: formData.get("observacao") as string,
      periodo: formData.get("periodo") as string,
      lista: formData.get("lista") as string,
      posicaoRanking: formData.get("posicaoRanking") as string,
      documentosEntregues:
        (formData.get("documentos") as string)
          ?.split(",")
          .map((s) => s.trim())
          .filter(Boolean) || [],
      updatedAt: serverTimestamp(),
    };

    try {
      if (editingEntry) {
        await updateDoc(
          doc(db, COLLECTIONS.FIES_PROUNI, editingEntry.id),
          payload,
        );
        onToast("Registro atualizado!");
      } else {
        await addDoc(collection(db, COLLECTIONS.FIES_PROUNI), {
          ...payload,
          unidade: profile.unidade || "",
          createdAt: serverTimestamp(),
        });
        onToast("Registro cadastrado!");
      }
      setIsModalOpen(false);
      setEditingEntry(null);
    } catch (err: any) {
      handleFirestoreError(err, OperationType.WRITE, COLLECTIONS.FIES_PROUNI);
      onToast("Erro ao salvar registro.", "error");
    }
  };

  const handleImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      onToast("Importando registros...");
      let successCount = 0;
      let errorCount = 0;

      const getVal = (row: any, ...keys: string[]) => {
        const rowKeys = Object.keys(row);
        for (const key of keys) {
          const foundKey = rowKeys.find(
            (k) => k.toLowerCase() === key.toLowerCase(),
          );
          if (foundKey && row[foundKey] !== undefined) return row[foundKey];
        }
        return undefined;
      };

      for (const row of data) {
        try {
          const rawCpf = String(getVal(row, "CPF", "cpf") || "");
          const cpf = rawCpf.replace(/\D/g, "");
          if (!cpf) continue;

          const payload = {
            nome: String(getVal(row, "Nome", "nome") || ""),
            cpf,
            telefone: String(getVal(row, "Telefone", "telefone") || ""),
            email: String(getVal(row, "Email", "email") || ""),
            endereco: String(getVal(row, "EndereÃ§o", "Endereco", "endereco") || ""),
            status: String(getVal(row, "Status", "status") || "Pendente"),
            tipo: (String(getVal(row, "Tipo", "tipo") || "PROUNI").toUpperCase() === "FIES"
              ? "FIES"
              : "PROUNI") as "FIES" | "PROUNI",
            bolsa: String(getVal(row, "Bolsa", "bolsa") || "INTEGRAL").toUpperCase().includes("PARCIAL") ? "PARCIAL" : "INTEGRAL",
            situacao: String(getVal(row, "SituaÃ§Ã£o", "Situacao", "situaÃ§Ã£o", "situacao") || "Candidato")
              .toLowerCase()
              .includes("outro curso")
              ? "Aluno (outro curso)"
              : String(getVal(row, "SituaÃ§Ã£o", "Situacao", "situaÃ§Ã£o", "situacao") || "")
                  .toLowerCase()
                  .includes("mesmo curso")
              ? "Aluno (mesmo curso)"
              : "Candidato",
            cotaPPI: String(getVal(row, "Cota PPI", "cota ppi", "Cota_PPI", "cotappi") || "").toLowerCase().includes("sim") ? "Sim" : "NÃ£o",
            curso: String(getVal(row, "Curso", "curso") || ""),
            posicaoRanking: String(getVal(row, "Ranking", "ranking") || ""),
            lista: String(getVal(row, "Lista", "lista") || ""),
            periodo: String(getVal(row, "Periodo", "PerÃ­odo", "periodo", "perÃ­odo") || ""),
            metodologia: String(getVal(row, "Metodologia", "metodologia") || ""),
            responsavelEntrevista: String(getVal(row, "ResponsÃ¡vel Entrevista", "Responsavel Entrevista", "responsavel entrevista") || ""),
            dataEntrevista: String(getVal(row, "Data Entrevista", "data entrevista") || ""),
            docsEntreguesStatus: String(
              getVal(row, "Status Docs", "status docs") || "Pendente",
            ) as any,
            inscricaoSales: String(getVal(row, "InscriÃ§Ã£o Sales", "Inscricao Sales", "inscricao sales") || ""),
            numeroMatricula: String(getVal(row, "NÃºmero MatrÃ­cula", "Numero Matricula", "numero matricula") || ""),
            digitalizaStatus: String(
              getVal(row, "Status Digitaliza", "status digitaliza") || "Pendente",
            ) as any,
            sisprouniStatus: String(getVal(row, "SISPROUNI", "sisprouni") || "Pendente") as any,
            tcbAssinado: String(getVal(row, "TCB Assinado", "tcb assinado")).toLowerCase() === "sim",
            documentosEntregues: String(getVal(row, "Documentos Entregues", "documentos entregues") || "")
              .split(",")
              .map((s) => s.trim())
              .filter(Boolean),
            observacao: String(getVal(row, "ObservaÃ§Ã£o", "Observacao", "observacao") || ""),
            unidade: profile.unidade || "",
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          };

          await addDoc(collection(db, COLLECTIONS.FIES_PROUNI), payload);
          successCount++;
        } catch (err) {
          console.error("Erro ao importar registro Fies/Prouni:", err);
          errorCount++;
        }
      }

      onToast(
        `ImportaÃ§Ã£o concluÃ­da: ${successCount} sucesso, ${errorCount} erros`,
        successCount > 0 ? "success" : "error",
      );
    });
    e.target.value = "";
  };

  const handleExport = () => {
    const exportData = filteredData.map((item) => ({
      Nome: item.nome,
      CPF: item.cpf,
      Telefone: item.telefone || "",
      Email: item.email || "",
      EndereÃ§o: item.endereco || "",
      Status: item.status || "",
      Tipo: item.tipo,
      Bolsa: item.bolsa,
      SituaÃ§Ã£o: item.situacao || "",
      "Cota PPI": item.cotaPPI || "",
      Curso: item.curso,
      Ranking: item.posicaoRanking || "",
      Lista: item.lista || "",
      Periodo: item.periodo || "",
      Metodologia: item.metodologia || "",
      "ResponsÃ¡vel Entrevista": item.responsavelEntrevista || "",
      "Data Entrevista": item.dataEntrevista || "",
      "Status Docs": item.docsEntreguesStatus || "",
      "InscriÃ§Ã£o Sales": item.inscricaoSales || "",
      "NÃºmero MatrÃ­cula": item.numeroMatricula || "",
      "Status Digitaliza": item.digitalizaStatus,
      SISPROUNI: item.sisprouniStatus || "Pendente",
      "TCB Assinado": item.tcbAssinado ? "Sim" : "NÃ£o",
      "Documentos Entregues": item.documentosEntregues?.join(", ") || "",
      ObservaÃ§Ã£o: item.observacao || "",
    }));
    exportToExcel(exportData, "Fies_Prouni");
  };

  const handleExportVagas = () => {
    const exportData = vagas.map((v) => ({
      PerÃ­odo: v.periodo || "",
      "Cod. Curso": v.codCurso || "",
      Curso: v.curso || "",
      Turno: v.turno || "",
      Metodologia: v.metodologia || "",
      Bolsa: v.bolsa || "",
      Vagas: v.vagas || 0,
      Unidade: v.unidade || "",
    }));
    exportToExcel(exportData, "Fies_Prouni_Vagas");
  };

  const handleImportVagas = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      onToast("Importando vagas...");
      let successCount = 0;
      let errorCount = 0;

      const getVal = (row: any, ...keys: string[]) => {
        const rowKeys = Object.keys(row);
        for (const key of keys) {
          const foundKey = rowKeys.find(
            (k) => k.toLowerCase() === key.toLowerCase(),
          );
          if (foundKey && row[foundKey] !== undefined) return row[foundKey];
        }
        return undefined;
      };

      for (const row of data) {
        try {
          const payload = {
            periodo: String(getVal(row, "PerÃ­odo", "Periodo", "perÃ­odo", "periodo") || ""),
            codCurso: String(getVal(row, "Cod. Curso", "cod curso", "cod. curso", "codCurso") || ""),
            curso: String(getVal(row, "Curso", "curso") || ""),
            turno: String(getVal(row, "Turno", "turno") || ""),
            metodologia: String(getVal(row, "Metodologia", "metodologia") || ""),
            bolsa: String(getVal(row, "Bolsa", "bolsa") || "") as "50%" | "100%",
            vagas: parseInt(String(getVal(row, "Vagas", "vagas")), 10) || 0,
            unidade: String(getVal(row, "Unidade", "unidade") || ""),
            createdAt: serverTimestamp(),
          };

          if (payload.curso && payload.periodo && payload.bolsa) {
            await addDoc(
              collection(db, COLLECTIONS.FIES_PROUNI_VAGAS),
              payload,
            );
            successCount++;
          }
        } catch (err) {
          console.error("Erro ao importar vaga:", err);
          errorCount++;
        }
      }

      onToast(
        `ImportaÃ§Ã£o concluÃ­da: ${successCount} sucesso, ${errorCount} erros`,
        successCount > 0 ? "success" : "error",
      );
    });
    e.target.value = "";
  };

  const [selectedEntries, setSelectedEntries] = useState<string[]>([]);

  const handleBulkDelete = async () => {
    if (selectedEntries.length === 0) return;
    if (
      window.confirm(
        `Deseja excluir ${selectedEntries.length} registros Fies/Prouni selecionados?`,
      )
    ) {
      try {
        for (const id of selectedEntries) {
          await deleteDoc(doc(db, COLLECTIONS.FIES_PROUNI, id));
        }
        onToast(`${selectedEntries.length} registros removidos.`);
        setSelectedEntries([]);
      } catch (err: any) {
        onToast("Erro ao excluir registros.", "error");
      }
    }
  };

  const handleDeleteIndividual = async (id: string) => {
    if (window.confirm("Deseja excluir este registro?")) {
      try {
        await deleteDoc(doc(db, COLLECTIONS.FIES_PROUNI, id));
        onToast("Registro removido.");
      } catch (err: any) {
        onToast("Erro ao excluir registro.", "error");
      }
    }
  };

  const toggleSelect = (id: string, checked: boolean) => {
    if (checked) {
      setSelectedEntries([...selectedEntries, id]);
    } else {
      setSelectedEntries(selectedEntries.filter((s) => s !== id));
    }
  };

  const toggleSelectAll = (checked: boolean) => {
    if (checked) {
      setSelectedEntries(filteredData.map((b) => b.id));
    } else {
      setSelectedEntries([]);
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div className="flex items-center gap-4">
          <h2 className="text-2xl font-bold text-gray-800">
            Acompanhamento Fies/Prouni
          </h2>
          <div className="flex bg-slate-100 p-1 rounded-xl">
            <button
              onClick={() => setActiveTab("informacoes")}
              className={`px-4 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === "informacoes" ? "bg-white text-blue-600 shadow-sm" : "text-slate-500 hover:text-slate-700"}`}
            >
              InformaÃ§Ãµes
            </button>
            <button
              onClick={() => setActiveTab("lista")}
              className={`px-4 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === "lista" ? "bg-white text-blue-600 shadow-sm" : "text-slate-500 hover:text-slate-700"}`}
            >
              Lista
            </button>
          </div>
        </div>
        <div className="flex space-x-2">
          {activeTab === "lista" ? (
            <>
              <button
                onClick={() => {
                  setEditingEntry(null);
                  setIsModalOpen(true);
                }}
                className="bg-indigo-600 text-white px-4 py-2 rounded-lg flex items-center space-x-2 hover:bg-indigo-700 transition-colors"
              >
                <Plus size={20} />
                <span>Novo Cadastro</span>
              </button>
              <label className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold cursor-pointer">
                <Upload size={18} />
                <span>Importar Lista</span>
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  className="hidden"
                  onChange={handleImport}
                />
              </label>
              <button
                onClick={handleExport}
                className="bg-slate-100 text-slate-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-200 transition-all text-sm font-bold"
              >
                <Download size={18} />
                <span>Exportar Excel</span>
              </button>
            </>
          ) : (
            <>
              <button
                onClick={() => {
                  setEditingVaga(null);
                  setIsVagaModalOpen(true);
                }}
                className="bg-indigo-600 text-white px-4 py-2 rounded-lg flex items-center space-x-2 hover:bg-indigo-700 transition-colors"
              >
                <Plus size={20} />
                <span>Nova Vaga</span>
              </button>
              <label className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold cursor-pointer">
                <Upload size={18} />
                <span>Importar Vagas</span>
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  className="hidden"
                  onChange={handleImportVagas}
                />
              </label>
              <button
                onClick={handleExportVagas}
                className="bg-slate-100 text-slate-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-200 transition-all text-sm font-bold"
              >
                <Download size={18} />
                <span>Exportar Excel</span>
              </button>
            </>
          )}
        </div>
      </div>

      {activeTab === "lista" && (
        <>
          {/* Dashboard Cards */}
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
            <StatCard
              title="Total Candidatos"
              value={stats.total}
              icon={Users}
              color="bg-blue-500"
            />
            <StatCard
              title="Pendentes Doc"
              value={stats.pendentes}
              icon={AlertCircle}
              color="bg-red-500"
            />
            <StatCard
              title="Docs Parciais"
              value={stats.parcial}
              icon={Clock}
              color="bg-amber-500"
            />
            <StatCard
              title="Docs Entregues"
              value={stats.entregaram}
              icon={CheckCircle2}
              color="bg-green-500"
            />
            <StatCard
              title="Com InscriÃ§Ã£o"
              value={stats.comInscricao}
              icon={FileText}
              color="bg-indigo-500"
            />
            <StatCard
              title="Com MatrÃ­cula"
              value={stats.comMatricula}
              icon={GraduationCap}
              color="bg-purple-500"
            />
            <StatCard
              title="Em AnÃ¡lise"
              value={stats.emAnalise}
              icon={Clock}
              color="bg-amber-500"
            />
            <StatCard
              title="Docs OK"
              value={stats.concluido}
              icon={ShieldCheck}
              color="bg-emerald-500"
            />
          </div>

          {/* Filters */}
          <div className="bg-white p-4 rounded-xl shadow-sm border border-gray-100 flex flex-wrap gap-4">
            <div className="flex-1 min-w-[200px] relative">
              <Search
                className="absolute left-3 top-1/2 -translate-y-1/2 text-gray-400"
                size={18}
              />
              <input
                type="text"
                placeholder="Pesquisar por nome, CPF ou curso..."
                className="w-full pl-10 pr-4 py-2 border border-gray-200 rounded-lg focus:ring-2 focus:ring-indigo-500 outline-none"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
              />
            </div>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={periodoFilter}
              onChange={(e) => setPeriodoFilter(e.target.value)}
            >
              <option value="">Todos os PerÃ­odos</option>
              {uniquePeriodos.map((p) => (
                <option key={p} value={p}>
                  {p}
                </option>
              ))}
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 max-w-[200px]"
              value={cursoFilter}
              onChange={(e) => setCursoFilter(e.target.value)}
            >
              <option value="">Todos os Cursos</option>
              {uniqueCursos.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={tipoFilter}
              onChange={(e) => setTipoFilter(e.target.value)}
            >
              <option value="">Fies & Prouni</option>
              <option value="FIES">Apenas FIES</option>
              <option value="PROUNI">Apenas PROUNI</option>
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={bolsaFilter}
              onChange={(e) => setBolsaFilter(e.target.value)}
            >
              <option value="">Todas as Bolsas</option>
              <option value="INTEGRAL">INTEGRAL</option>
              <option value="PARCIAL">PARCIAL</option>
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={situacaoFilter}
              onChange={(e) => setSituacaoFilter(e.target.value)}
            >
              <option value="">Todas as SituaÃ§Ãµes</option>
              {uniqueSituacoes.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={listaFilter}
              onChange={(e) => setListaFilter(e.target.value)}
            >
              <option value="">Todas as Listas</option>
              {uniqueListas.map((l) => (
                <option key={l} value={l}>
                  {l}
                </option>
              ))}
            </select>
            <select
              className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
            >
              <option value="">Todos os Status</option>
              {uniqueStatuses.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>

          {/* Table */}
          <div className="bg-white rounded-xl shadow-sm border border-gray-100 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left">
                <thead className="bg-gray-50 border-b border-gray-100">
                  <tr>
                    <th className="px-6 py-4">
                      <input
                        type="checkbox"
                        checked={
                          selectedEntries.length === filteredData.length &&
                          filteredData.length > 0
                        }
                        onChange={(e) => toggleSelectAll(e.target.checked)}
                      />
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      Candidato
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      Lista/Status
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      Tipo/Bolsa
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      Curso/Metodologia
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      DocumentaÃ§Ã£o
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      Digitaliza
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600">
                      TCB
                    </th>
                    <th className="px-6 py-4 text-sm font-semibold text-gray-600 flex items-center gap-4">
                      {selectedEntries.length > 0 && (
                        <button
                          onClick={handleBulkDelete}
                          className="text-rose-600 font-bold hover:underline"
                        >
                          excluir selecionados
                        </button>
                      )}
                      {selectedEntries.length > 0 && botConfig.url && (
                        <button
                          onClick={() => {
                            const selectedObjs = data.filter((g) =>
                              selectedEntries.includes(g.id),
                            );
                            const payloads = selectedObjs.map((item) => {
                              const isMatAcadOk =
                                item.numeroMatricula &&
                                item.numeroMatricula.trim().length > 0;
                              const type = isMatAcadOk
                                ? "fiesProuni_1"
                                : "fiesProuni_0";
                              const msgTemplate = whatsappMessages.find(
                                (m) =>
                                  m.tipo === type || m.tipo === "fiesProuni",
                              );
                              const text = msgTemplate
                                ? replaceMessageVariables(
                                    msgTemplate.texto,
                                    item,
                                  )
                                : `OlÃ¡ ${item.nome}, tudo bem?`;
                              return {
                                telefone: item.telefone,
                                message: text,
                                nome: item.nome,
                              };
                            });
                            onMassSendBot(payloads);
                            setSelectedEntries([]);
                          }}
                          className="text-blue-600 font-bold hover:underline py-1 px-2 bg-blue-50 rounded-lg flex items-center gap-1"
                        >
                          <Bot size={14} /> Em Massa
                        </button>
                      )}
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-50">
                  {filteredData.map((item) => (
                    <tr
                      key={item.id}
                      className="hover:bg-gray-50/50 transition-colors"
                    >
                      <td className="px-6 py-4">
                        <input
                          type="checkbox"
                          checked={selectedEntries.includes(item.id)}
                          onChange={(e) =>
                            toggleSelect(item.id, e.target.checked)
                          }
                        />
                      </td>
                      <td className="px-6 py-4">
                        <div className="font-medium text-gray-900">
                          {item.nome || "Sem nome"}
                        </div>
                        <div className="text-[10px] font-bold text-indigo-500">
                          Ranking: {item.posicaoRanking || "-"}
                        </div>
                        <div className="text-xs text-gray-500">
                          {formatCPF(item.cpf || "")}
                        </div>
                        <div className="text-xs text-gray-400">
                          {item.periodo}
                        </div>
                      </td>
                      <td className="px-6 py-4">
                        <div className="text-sm font-bold text-indigo-600">
                          {item.lista || "-"}
                        </div>
                        <div className="text-[10px] text-slate-500 uppercase font-bold">
                          {item.status || "Sem Status"}
                        </div>
                      </td>
                      <td className="px-6 py-4">
                        <span
                          className={`px-2 py-1 rounded-full text-xs font-bold ${item.tipo === "FIES" ? "bg-blue-100 text-blue-700" : "bg-orange-100 text-orange-700"}`}
                        >
                          {item.tipo}
                        </span>
                        <div className="text-xs text-gray-500 mt-1 font-bold">
                          {item.bolsa}
                        </div>
                        {item.situacao && (
                          <div className="text-[10px] text-gray-400 mt-1">
                            Sit.: {item.situacao}
                          </div>
                        )}
                        {item.cotaPPI && (
                          <div className="text-[10px] text-gray-400">
                            PPI: {item.cotaPPI}
                          </div>
                        )}
                      </td>
                      <td className="px-6 py-4">
                        <div className="text-sm text-gray-700">
                          {item.curso}
                        </div>
                        <div className="text-xs text-gray-500">
                          {item.metodologia}
                        </div>
                      </td>
                      <td className="px-6 py-4">
                        <span
                          className={`px-2 py-1 rounded-full text-[10px] font-bold ${
                            item.docsEntreguesStatus === "Sim"
                              ? "bg-green-100 text-green-700"
                              : item.docsEntreguesStatus === "Parcial"
                                ? "bg-amber-100 text-amber-700"
                                : "bg-red-100 text-red-700"
                          }`}
                        >
                          {item.docsEntreguesStatus || "Pendente"}
                        </span>
                        <div className="text-[10px] text-slate-400 mt-1">
                          {item.documentosEntregues?.length || 0} docs
                        </div>
                      </td>
                      <td className="px-6 py-4">
                        <span
                          className={`px-2 py-1 rounded-full text-xs font-medium ${
                            item.digitalizaStatus === "ConcluÃ­do"
                              ? "bg-green-100 text-green-700"
                              : item.digitalizaStatus === "Em AnÃ¡lise"
                                ? "bg-amber-100 text-amber-700"
                                : "bg-gray-100 text-gray-600"
                          }`}
                        >
                          {item.digitalizaStatus}
                        </span>
                      </td>
                      <td className="px-6 py-4">
                        {item.tcbAssinado ? (
                          <CheckCircle2 className="text-green-500" size={20} />
                        ) : (
                          <Clock className="text-gray-300" size={20} />
                        )}
                      </td>
                      <td className="px-6 py-4">
                        <div className="flex items-center space-x-2">
                          <button
                            onClick={() => {
                              setEditingEntry(item);
                              setIsModalOpen(true);
                            }}
                            className="text-indigo-600 hover:text-indigo-800 font-medium text-sm p-2 hover:bg-indigo-50 rounded-lg transition-all"
                            title="Editar"
                          >
                            <Edit2 size={18} />
                          </button>
                          {item.telefone && (
                            <>
                              {botConfig.url && (
                                <button
                                  onClick={() => {
                                    const isMatAcadOk =
                                      item.numeroMatricula &&
                                      item.numeroMatricula.trim().length > 0;
                                    const type = isMatAcadOk
                                      ? "fiesProuni_1"
                                      : "fiesProuni_0";
                                    const msgObj = whatsappMessages.find(
                                      (m) =>
                                        m.tipo === type ||
                                        m.tipo === "fiesProuni",
                                    );
                                    const msg = replaceMessageVariables(
                                      msgObj
                                        ? msgObj.texto
                                        : `OlÃ¡ [nome], tudo bem?`,
                                      item,
                                    );
                                    onSendBot(item.telefone, msg);
                                  }}
                                  className="text-blue-600 hover:text-blue-800 p-2 hover:bg-blue-50 rounded-lg transition-all"
                                  title="Enviar pelo Bot ARGO'S"
                                >
                                  <Bot size={18} />
                                </button>
                              )}
                              <a
                                href={getWhatsAppUrl(
                                  item.telefone,
                                  (() => {
                                    const isMatAcadOk =
                                      item.numeroMatricula &&
                                      item.numeroMatricula.trim().length > 0;
                                    const type = isMatAcadOk
                                      ? "fiesProuni_1"
                                      : "fiesProuni_0";
                                    const msg = whatsappMessages.find(
                                      (m) =>
                                        m.tipo === type ||
                                        m.tipo === "fiesProuni",
                                    );
                                    if (msg)
                                      return replaceMessageVariables(
                                        msg.texto,
                                        item,
                                      );
                                    return `OlÃ¡ ${item.nome}, tudo bem?`;
                                  })(),
                                )}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="text-emerald-600 hover:text-emerald-800 p-2 hover:bg-emerald-50 rounded-lg transition-all"
                                title="Enviar WhatsApp"
                              >
                                <MessageSquare size={18} />
                              </a>
                            </>
                          )}
                          <button
                            onClick={() => handleDeleteIndividual(item.id)}
                            className="text-rose-400 hover:text-rose-600 p-2 hover:bg-rose-50 rounded-lg transition-all"
                            title="Excluir"
                          >
                            <Trash2 size={18} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}

      {activeTab === "informacoes" && (
        <div className="space-y-6">
          {/* Filters for Vagas */}
          <div className="bg-white p-4 rounded-xl shadow-sm border border-gray-100 flex flex-wrap gap-4">
            <div className="flex flex-col gap-1">
              <label className="text-[10px] font-bold text-slate-400 uppercase ml-1">
                Semestre / PerÃ­odo
              </label>
              <select
                className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 text-sm"
                value={vagasPeriodoFilter}
                onChange={(e) => setVagasPeriodoFilter(e.target.value)}
              >
                <option value="">Todos os Semestres</option>
                {periodos.map((p) => (
                  <option key={p.id} value={p.nome}>
                    {p.nome}
                  </option>
                ))}
              </select>
            </div>
            <div className="flex flex-col gap-1">
              <label className="text-[10px] font-bold text-slate-400 uppercase ml-1">
                Metodologia
              </label>
              <select
                className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 text-sm"
                value={vagasMetodologiaFilter}
                onChange={(e) => setVagasMetodologiaFilter(e.target.value)}
              >
                <option value="">Todas as Metodologias</option>
                {uniqueMetodologias.map((m) => (
                  <option key={m} value={m}>
                    {m}
                  </option>
                ))}
              </select>
            </div>
            <div className="flex flex-col gap-1">
              <label className="text-[10px] font-bold text-slate-400 uppercase ml-1">
                Bolsa
              </label>
              <select
                className="px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 text-sm"
                value={vagasBolsaFilter}
                onChange={(e) => setVagasBolsaFilter(e.target.value)}
              >
                <option value="">Todas as Bolsas</option>
                <option value="50%">50%</option>
                <option value="100%">100%</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm flex items-center space-x-4">
              <div className="p-3 bg-blue-500 rounded-xl text-white">
                <FileText size={24} />
              </div>
              <div>
                <p className="text-sm font-medium text-slate-500">
                  Total de Vagas
                </p>
                <h3 className="text-2xl font-bold text-slate-900">
                  {vagasStats.totalVagas}
                </h3>
              </div>
            </div>
            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm flex items-center space-x-4 border-l-4 border-l-emerald-500">
              <div className="p-3 bg-emerald-500 rounded-xl text-white">
                <ShieldCheck size={24} />
              </div>
              <div>
                <p className="text-sm font-medium text-slate-500">
                  Bolsas 100%
                </p>
                <h3 className="text-2xl font-bold text-emerald-600">
                  {vagasStats.total100}
                </h3>
              </div>
            </div>
            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm flex items-center space-x-4 border-l-4 border-l-blue-500">
              <div className="p-3 bg-blue-500 rounded-xl text-white">
                <BookOpen size={24} />
              </div>
              <div>
                <p className="text-sm font-medium text-slate-500">Bolsas 50%</p>
                <h3 className="text-2xl font-bold text-blue-600">
                  {vagasStats.total50}
                </h3>
              </div>
            </div>
          </div>

          <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider">
                    <th className="p-4 font-bold border-b border-slate-100">
                      PerÃ­odo
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100">
                      Cod. Curso
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100">
                      Curso
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100 text-center">
                      Turno
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100 text-center">
                      Metodologia
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100 text-center">
                      Bolsa
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100 text-center">
                      Vagas
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100 text-right">
                      AÃ§Ãµes
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm divide-y divide-slate-50">
                  {filteredVagas.length === 0 ? (
                    <tr>
                      <td
                        colSpan={8}
                        className="p-8 text-center text-slate-400"
                      >
                        Nenhuma vaga cadastrada.
                      </td>
                    </tr>
                  ) : (
                    filteredVagas.map((vaga) => (
                      <tr
                        key={vaga.id}
                        className="hover:bg-slate-50/50 transition-colors"
                      >
                        <td className="p-4 font-medium text-slate-700">
                          {vaga.periodo}
                        </td>
                        <td className="p-4 font-mono text-slate-500">
                          {vaga.codCurso}
                        </td>
                        <td className="p-4 font-medium text-slate-800">
                          {vaga.curso}
                        </td>
                        <td className="p-4 text-center text-slate-600">
                          {vaga.turno}
                        </td>
                        <td className="p-4 text-center text-slate-600">
                          {vaga.metodologia}
                        </td>
                        <td className="p-4 text-center">
                          <span
                            className={`inline-block px-2.5 py-1 rounded-full text-xs font-bold ${vaga.bolsa === "100%" ? "bg-emerald-100 text-emerald-700" : "bg-blue-100 text-blue-700"}`}
                          >
                            {vaga.bolsa}
                          </span>
                        </td>
                        <td className="p-4 text-center font-bold text-slate-800">
                          {vaga.vagas}
                        </td>
                        <td className="p-4 text-right">
                          <div className="flex justify-end gap-2">
                            <button
                              onClick={() => {
                                setEditingVaga(vaga);
                                setIsVagaModalOpen(true);
                              }}
                              className="text-slate-400 hover:text-blue-600 p-2 hover:bg-blue-50 rounded-lg transition-all"
                            >
                              <Edit2 size={18} />
                            </button>
                            <button
                              onClick={() => handleDeleteVaga(vaga.id)}
                              className="text-rose-400 hover:text-rose-600 p-2 hover:bg-rose-50 rounded-lg transition-all"
                            >
                              <Trash2 size={18} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Modal */}
      <AnimatePresence>
        {isModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl w-full max-w-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="p-6 border-b border-gray-100 flex justify-between items-center sticky top-0 bg-white z-10">
                <h3 className="text-xl font-bold text-gray-800">
                  {editingEntry
                    ? "Editar Registro"
                    : "Novo Cadastro Fies/Prouni"}
                </h3>
                <button
                  onClick={() => setIsModalOpen(false)}
                  className="text-gray-400 hover:text-gray-600"
                >
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleSave} className="p-6 space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Nome Completo
                    </label>
                    <input
                      name="nome"
                      defaultValue={editingEntry?.nome}
                      required
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      CPF
                    </label>
                    <input
                      name="cpf"
                      value={cpfInput}
                      onChange={(e) =>
                        setCpfInput(formatCPF(e.target.value || ""))
                      }
                      required
                      placeholder="000.000.000-00"
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Telefone
                    </label>
                    <input
                      name="telefone"
                      defaultValue={editingEntry?.telefone}
                      onChange={(e) => {
                        e.target.value = formatPhone(e.target.value);
                      }}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Email
                    </label>
                    <input
                      name="email"
                      type="email"
                      defaultValue={editingEntry?.email}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      EndereÃ§o
                    </label>
                    <input
                      name="endereco"
                      defaultValue={editingEntry?.endereco}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Status
                    </label>
                    <select
                      name="status"
                      defaultValue={editingEntry?.status || "Pendente"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="Pendente">Pendente</option>
                      <option value="Aprovado">Aprovado</option>
                      <option value="Reprovado">Reprovado</option>
                      <option value="Em AnÃ¡lise">Em AnÃ¡lise</option>
                      <option value="Desistente">Desistente</option>
                      <option value="NÃ£o compareceu">NÃ£o compareceu</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Tipo
                    </label>
                    <select
                      name="tipo"
                      defaultValue={editingEntry?.tipo || "PROUNI"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="FIES">FIES</option>
                      <option value="PROUNI">PROUNI</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Bolsa
                    </label>
                    <select
                      name="bolsa"
                      defaultValue={editingEntry?.bolsa || "INTEGRAL"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="INTEGRAL">INTEGRAL</option>
                      <option value="PARCIAL">PARCIAL</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      SituaÃ§Ã£o
                    </label>
                    <select
                      name="situacao"
                      defaultValue={editingEntry?.situacao || "Candidato"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="Candidato">Candidato</option>
                      <option value="Aluno (mesmo curso)">Aluno (mesmo curso)</option>
                      <option value="Aluno (outro curso)">Aluno (outro curso)</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Cota PPI
                    </label>
                    <select
                      name="cotaPPI"
                      defaultValue={editingEntry?.cotaPPI || "NÃ£o"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="Sim">Sim</option>
                      <option value="NÃ£o">NÃ£o</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      PerÃ­odo
                    </label>
                    <input
                      name="periodo"
                      defaultValue={editingEntry?.periodo}
                      placeholder="Ex: 2025.1"
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Lista
                    </label>
                    <input
                      name="lista"
                      defaultValue={editingEntry?.lista}
                      placeholder="Ex: Lista 1"
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      PosiÃ§Ã£o no Ranking
                    </label>
                    <input
                      name="posicaoRanking"
                      defaultValue={editingEntry?.posicaoRanking}
                      placeholder="Ex: 15Âº"
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Curso
                    </label>
                    <input
                      name="curso"
                      defaultValue={editingEntry?.curso}
                      required
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Metodologia
                    </label>
                    <input
                      name="metodologia"
                      defaultValue={editingEntry?.metodologia}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      InscriÃ§Ã£o Sales
                    </label>
                    <input
                      name="inscricaoSales"
                      defaultValue={editingEntry?.inscricaoSales}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      NÃºmero MatrÃ­cula
                    </label>
                    <input
                      name="numeroMatricula"
                      defaultValue={editingEntry?.numeroMatricula}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Status Digitaliza
                    </label>
                    <select
                      name="digitalizaStatus"
                      defaultValue={
                        editingEntry?.digitalizaStatus || "NÃ£o Postado"
                      }
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="NÃ£o Postado">NÃ£o Postado</option>
                      <option value="Em AnÃ¡lise">Em AnÃ¡lise</option>
                      <option value="ConcluÃ­do">ConcluÃ­do</option>
                      <option value="Documento reprovado">
                        Documento reprovado
                      </option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Status Documentos
                    </label>
                    <select
                      name="docsEntreguesStatus"
                      defaultValue={
                        editingEntry?.docsEntreguesStatus || "Pendente"
                      }
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="Pendente">Pendente</option>
                      <option value="Parcial">Parcial</option>
                      <option value="Sim">Sim (Tudo Entregue)</option>
                      <option value="NÃ£o compareceu">NÃ£o compareceu</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      SISPROUNI
                    </label>
                    <select
                      name="sisprouniStatus"
                      defaultValue={editingEntry?.sisprouniStatus || "Pendente"}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="Pendente">Pendente</option>
                      <option value="Aprovado">Aprovado</option>
                      <option value="Reprovado">Reprovado</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      ResponsÃ¡vel Entrevista
                    </label>
                    <input
                      name="responsavelEntrevista"
                      defaultValue={
                        editingEntry?.responsavelEntrevista || profile.name
                      }
                      readOnly={!isAdmin}
                      className={`w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 ${!isAdmin ? "bg-slate-50 text-slate-500" : ""}`}
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Data Entrevista
                    </label>
                    <input
                      name="dataEntrevista"
                      type="date"
                      defaultValue={
                        editingEntry?.dataEntrevista ||
                        new Date().toISOString().split("T")[0]
                      }
                      readOnly={!isAdmin}
                      className={`w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 ${!isAdmin ? "bg-slate-50 text-slate-500" : ""}`}
                    />
                  </div>
                  <div className="flex items-center space-x-2 pt-8">
                    <input
                      type="checkbox"
                      name="tcbAssinado"
                      defaultChecked={editingEntry?.tcbAssinado}
                      className="w-5 h-5 text-indigo-600 rounded focus:ring-indigo-500"
                    />
                    <label className="text-sm font-medium text-gray-700">
                      TCB Assinado
                    </label>
                  </div>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Documentos Entregues (separados por vÃ­rgula)
                  </label>
                  <input
                    name="documentos"
                    defaultValue={editingEntry?.documentosEntregues?.join(", ")}
                    placeholder="Ex: RG, CPF, Diploma"
                    className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    ObservaÃ§Ãµes / O que falta
                  </label>
                  <textarea
                    name="observacao"
                    defaultValue={editingEntry?.observacao}
                    rows={3}
                    className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                </div>
                <div className="pt-4">
                  <button
                    type="submit"
                    className="w-full bg-indigo-600 text-white py-3 rounded-xl font-bold hover:bg-indigo-700 transition-colors shadow-lg shadow-indigo-200"
                  >
                    {editingEntry ? "Salvar AlteraÃ§Ãµes" : "Cadastrar Candidato"}
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}

        {isVagaModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl w-full max-w-lg"
            >
              <div className="p-6 border-b border-gray-100 flex justify-between items-center bg-white rounded-t-2xl">
                <h3 className="text-xl font-bold text-gray-800">
                  {editingVaga ? "Editar Vaga" : "Nova Vaga"}
                </h3>
                <button
                  onClick={() => setIsVagaModalOpen(false)}
                  className="text-gray-400 hover:text-gray-600 transition-colors"
                >
                  <X size={24} />
                </button>
              </div>

              <form onSubmit={handleSaveVaga} className="p-6 space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      PerÃ­odo
                    </label>
                    <input
                      name="periodo"
                      required
                      defaultValue={editingVaga?.periodo}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Cod. Curso
                    </label>
                    <input
                      name="codCurso"
                      required
                      defaultValue={editingVaga?.codCurso}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Curso
                    </label>
                    <input
                      name="curso"
                      required
                      defaultValue={editingVaga?.curso}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Turno
                    </label>
                    <select
                      name="turno"
                      required
                      defaultValue={editingVaga?.turno}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="">Selecione</option>
                      <option value="ManhÃ£">ManhÃ£</option>
                      <option value="Tarde">Tarde</option>
                      <option value="Noite">Noite</option>
                      <option value="Integral">Integral</option>
                      <option value="EAD">EAD</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Metodologia
                    </label>
                    <select
                      name="metodologia"
                      required
                      defaultValue={editingVaga?.metodologia}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="">Selecione</option>
                      <option value="Presencial">Presencial</option>
                      <option value="EAD">EAD</option>
                      <option value="HÃ­brido">HÃ­brido</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Bolsa
                    </label>
                    <select
                      name="bolsa"
                      required
                      defaultValue={editingVaga?.bolsa}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="">Selecione</option>
                      <option value="50%">50%</option>
                      <option value="100%">100%</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Vagas
                    </label>
                    <input
                      name="vagas"
                      type="number"
                      required
                      min="0"
                      defaultValue={editingVaga?.vagas}
                      className="w-full px-4 py-2 border border-gray-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                </div>
                <div className="pt-4">
                  <button
                    type="submit"
                    className="w-full bg-blue-600 text-white py-3 rounded-xl font-bold hover:bg-blue-700 transition-colors shadow-lg shadow-blue-200"
                  >
                    {editingVaga ? "Salvar AlteraÃ§Ãµes" : "Cadastrar Vaga"}
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

export default function App() {
  const [analysisSchemes, setAnalysisSchemes] = useState<AnalysisScheme[]>([]);
  const [user, setUser] = useState<User | null>(null);
  const [profile, setProfile] = useState<UserProfile | null>(null);
  const [loading, setLoading] = useState(true);
  const [currentView, setCurrentView] = useState(() => {
    const params = new URLSearchParams(window.location.search);
    return params.get("view") || "cadastro";
  });
  const [toast, setToast] = useState<{
    message: string;
    type: "success" | "error";
  } | null>(null);
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [insumosBaixas, setInsumosBaixas] = useState<InsumoBaixa[]>([]);
  const [isOnline, setIsOnline] = useState<boolean>(
    typeof navigator !== "undefined" ? navigator.onLine : true,
  );

  useEffect(() => {
    if (typeof window === "undefined") return;
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener("online", handleOnline);
    window.addEventListener("offline", handleOffline);

    return () => {
      window.removeEventListener("online", handleOnline);
      window.removeEventListener("offline", handleOffline);
    };
  }, []);

  // Data States
  const [salesContacts, setSalesContacts] = useState<SalesContact[]>([]);
  const [leads, setLeads] = useState<Lead[]>([]);
  const [users, setUsers] = useState<UserProfile[]>([]);
  const [bases, setBases] = useState<BaseEntry[]>([]);
  const [gap, setGap] = useState<GapEntry[]>([]);
  const [isencoes, setIsencoes] = useState<IsencaoEntry[]>([]);
  const [solicitacoesManutencao, setSolicitacoesManutencao] = useState<SolicitacaoManutencao[]>([]);
  const [fiesProuni, setFiesProuni] = useState<FiesProuniEntry[]>([]);
  const [fiesProuniVagas, setFiesProuniVagas] = useState<FiesProuniVaga[]>([]);
  const [campanhas, setCampanhas] = useState<Campanha[]>([]);
  const [bomDia, setBomDia] = useState<BomDiaCaptacao[]>([]);
  const [forecast, setForecast] = useState<ForecastCaptacao[]>([]);
  const [metaDia, setMetaDia] = useState<MetaDia[]>([]);
  const [metaSM, setMetaSM] = useState<MetaSM[]>([]);
  const [metaCursos, setMetaCursos] = useState<MetaCurso[]>([]);
  const [qgLigacoes, setQgLigacoes] = useState<QgLigacao[]>([]);
  const [planner, setPlanner] = useState<PlannerTask[]>([]);
  const [periodos, setPeriodos] = useState<PeriodoCaptacao[]>([]);
  const [calendarioAcoes, setCalendarioAcoes] = useState<CalendarioAcao[]>([]);
  const [empresasParceiras, setEmpresasParceiras] = useState<EmpresaParceira[]>(
    [],
  );
  const [controleConcorrencia, setControleConcorrencia] = useState<
    ControleConcorrencia[]
  >([]);
  const [whatsappMessages, setWhatsappMessages] = useState<WhatsAppMessage[]>(
    [],
  );
  const [activeWhatsappTemplates, setActiveWhatsappTemplates] = useState<
    Record<string, string>
  >({});
  const [links, setLinks] = useState<LinkUtil[]>([]);
  const [mapao, setMapao] = useState<MapaoAcademicoEntry[]>([]);
  const [basesDisparo, setBasesDisparo] = useState<BaseDisparoEntry[]>([]);
  const [basesRenovacao, setBasesRenovacao] = useState<BaseEntry[]>([]);
  const [cursos, setCursos] = useState<CursoDisponivel[]>([]);
  const uniqueUnidades = useMemo(() => {
    return Array.from(
      new Set((cursos || []).map((c) => c.nomeUnidade).filter(Boolean)),
    ).sort();
  }, [cursos]);
  const [pedidosCursos, setPedidosCursos] = useState<PedidoCursoEntry[]>([]);
  const [ligacoes, setLigacoes] = useState<Ligacao[]>([]);
  const [insumosPedidos, setInsumosPedidos] = useState<InsumoPedido[]>([]);
  const [insumosEstoque, setInsumosEstoque] = useState<InsumoEstoque[]>([]);
  const [insumosPedidosComercial, setInsumosPedidosComercial] = useState<
    InsumoPedidoComercial[]
  >([]);
  const [insumosEstoqueComercial, setInsumosEstoqueComercial] = useState<
    InsumoEstoqueComercial[]
  >([]);
  const [botConfig, setBotConfig] = useState<BotConfig>({
    url: "",
    active: false,
  });
  const [botStatuses, setBotStatuses] = useState<
    Record<
      string,
      {
        status: string;
        pairingCode?: string;
        qrCode?: string;
        qrUrl?: string;
        active?: boolean;
      }
    >
  >({});
  const [showInjectModal, setShowInjectModal] = useState(false);
  const [injectBotNumber, setInjectBotNumber] = useState("");
  const [injectSessionData, setInjectSessionData] = useState("");
  const [initialActionData, setInitialActionData] =
    useState<Partial<CalendarioAcao> | null>(null);
  const [activePopup, setActivePopup] = useState<{
    title: string;
    message: string;
  } | null>(null);
  const [isProfileModalOpen, setIsProfileModalOpen] = useState(false);
  const [massSendProgress, setMassSendProgress] = useState<{
    total: number;
    sent: number;
    active: boolean;
    info: string;
  }>({ total: 0, sent: 0, active: false, info: "" });
  const [isMassSendPaused, setIsMassSendPaused] = useState(false);
  const massSendControlRef = React.useRef({ paused: false, cancelled: false });

  const showToast = (
    message: string,
    type: "success" | "error" = "success",
  ) => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 4000);
  };

  const showPopup = (title: string, message: string) => {
    setActivePopup({ title, message });
  };

  const canView = (view: string) => {
    if (!profile) return false;
    if (
      profile.email === "canaldonutri@gmail.com" ||
      profile.email === "marcos.teixeira@estacio.br" ||
      profile.role === "Admin Master"
    ) {
      return true;
    }
    const isComercial =
      localStorage.getItem("servidor_selected") === "comercial";
    if (profile.role === ROLES.FINANCEIRO) {
      if (isComercial) {
        return ["controlePagamentos", "controleInsumosComercial"].includes(view);
      } else {
        return VIEW_PERMISSIONS[view]?.includes(profile.role) || false;
      }
    }
    return VIEW_PERMISSIONS[view]?.includes(profile.role) || false;
  };

  const callBotApi = async (
    path: string,
    options: { method?: "GET" | "POST"; body?: any } = {},
  ) => {
    // Determine the exact URL to fetch from, using the requested Railway API directly for send actions
    const directUrl =
      path === "/api/send"
        ? "https://argoscliente-production-170b.up.railway.app/api/send"
        : botConfig.url
          ? `${botConfig.url.endsWith("/") ? botConfig.url.slice(0, -1) : botConfig.url}${path}`
          : `https://argoscliente-production-170b.up.railway.app${path}`;

    const fetchOptions: RequestInit = {
      method: options.method || "GET",
      headers: {
        "Content-Type": "application/json",
      },
    };
    if (options.method === "POST" && options.body) {
      fetchOptions.body = JSON.stringify(options.body);
    }

    const response = await fetch(directUrl, fetchOptions);
    if (!response.ok) {
      const isJson = response.headers
        .get("content-type")
        ?.includes("application/json");
      const json = isJson ? await response.json().catch(() => ({})) : {};
      throw new Error(
        json.error ||
          json.message ||
          `Erro ao conectar ao Bot (${response.status})`,
      );
    }

    const contentType = response.headers.get("content-type") || "";
    if (!contentType.includes("application/json")) {
      const text = await response.text();
      throw new Error(
        `O Bot no Railway retornou uma resposta inesperada (formato nÃ£o-JSON). O bot pode estar offline ou em reinicializaÃ§Ã£o.`,
      );
    }

    const resData = await response.json();

    // Support either direct raw JSON responses or wrapper structures with { success: boolean, data?: any }
    if (
      resData !== null &&
      typeof resData === "object" &&
      "success" in resData
    ) {
      if (!resData.success) {
        throw new Error(resData.data?.error || resData.error || `Falha no bot`);
      }
      return "data" in resData ? resData.data : resData;
    }

    return resData;
  };

  const sendAppWhatsApp = async (recipientPhone: string, message: string) => {
    let rawPhone = recipientPhone.replace(/\D/g, "");
    if (rawPhone.startsWith("0")) rawPhone = rawPhone.substring(1);
    if (rawPhone.length === 10 || rawPhone.length === 11) {
      rawPhone = `55${rawPhone}`;
    }
    if (!rawPhone) return;

    try {
      const finalMessage =
        message +
        "\n\nPor favor nÃ£o responder nesse whatsapp. Pois ele Ã© apenas um numero de assistÃªncia de envio.";
      await callBotApi("/api/send", {
        method: "POST",
        body: {
          botNumber: "5524993346717",
          number: rawPhone,
          message: finalMessage,
          force: true,
          manual: true,
        },
      });
      console.log(`WhatsApp sent to ${rawPhone} via bot 5524993346717`);
    } catch (err) {
      console.error("Error sending WhatsApp notification:", err);
    }
  };

  const sendAppTelegram = async (
    telegramHandleOrId: string,
    message: string,
  ) => {
    if (!telegramHandleOrId) return;
    const targetUrl = botConfig?.telegramBotUrl || "";
    const apiKey = botConfig?.telegramApiKey || "";
    if (!targetUrl) {
      console.log("Telegram Bot URL not configured in botConfig.");
      return;
    }
    try {
      const chatId = telegramHandleOrId.trim();
      const response = await fetch("/api/bot-proxy", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          targetUrl,
          method: "POST",
          headers: {
            "x-api-key": apiKey,
          },
          body: {
            chatId,
            mensagem: message,
          },
        }),
      });
      const resData = await response.json();
      if (!response.ok || !resData.success) {
        console.error(
          "Failed to send Telegram message at root:",
          resData.error || "Unknown error",
        );
      } else {
        console.log(`Telegram message sent to ${chatId}`);
      }
    } catch (err) {
      console.error("Error calling Telegram bot-proxy at root:", err);
    }
  };

  const handleSendBotMessage = async (
    telefone: string,
    message: string,
    contactName?: string,
  ) => {
    const currentBotNumber = profile?.botNumber;
    let safeBotNumber = currentBotNumber
      ? currentBotNumber.replace(/\D/g, "")
      : "";

    // Auto-fallback: if the user's personal bot number is offline, not active,
    // or not set, look for any online bot session in the system to route the dispatch.
    const isUserBotOnline =
      safeBotNumber && (botStatuses as any)[safeBotNumber]?.status === "online";

    if (!isUserBotOnline) {
      const firstOnlineBot = Object.entries(botStatuses).find(
        ([_, info]) => (info as any)?.status === "online",
      )?.[0];
      if (firstOnlineBot) {
        console.log(
          `Fallback bot activated: Routing message via active online session: ${firstOnlineBot}`,
        );
        safeBotNumber = firstOnlineBot;
      } else if (!safeBotNumber) {
        showToast(
          "VocÃª ainda nÃ£o tem um nÃºmero de WhatsApp configurado (AdministraÃ§Ã£o -> GestÃ£oPro) e nenhum bot estÃ¡ ativo no momento.",
          "error",
        );
        return;
      }
    }

    // Format phone: remove non-numeric, strip leading zero if present
    let rawPhone = telefone.replace(/\D/g, "");
    if (rawPhone.startsWith("0")) rawPhone = rawPhone.substring(1);
    // Add country code if not present and has standard length
    if (rawPhone.length === 10 || rawPhone.length === 11) {
      rawPhone = `55${rawPhone}`;
    }

    try {
      const isTargetBot = safeBotNumber === "5524993346717";
      const finalMessage = isTargetBot
        ? message +
          "\n\nPor favor nÃ£o responder nesse whatsapp. Pois ele Ã© apenas um numero de assistÃªncia de envio."
        : message;

      await callBotApi("/api/send", {
        method: "POST",
        body: {
          botNumber: safeBotNumber,
          number: rawPhone,
          message: finalMessage,
          contactName: contactName || "",
          force: true,
          manual: true,
        },
      });
      showToast("Mensagem enviada com sucesso pelo Bot ARGO'S!");

      // Log to CRM
      try {
        let sentiment = "Neutro";
        try {
          const res = await fetch("/api/crm/sentiment", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ text: message }),
          });
          const data = await res.json();
          if (data.success && data.sentiment) {
            sentiment = data.sentiment;
          }
        } catch (e) {
          console.error("Error analyzing sentiment:", e);
        }

        const msgData = {
          text: message,
          senderId: profile?.uid || "system",
          senderName: profile?.name || "System",
          senderRole: profile?.role || "",
          receiverPhone: rawPhone,
          timestamp: serverTimestamp(),
          type: "sent",
          status: "sent",
        };
        await addDoc(collection(db, COLLECTIONS.MESSAGES), msgData);

        // Update or Create conversation
        await setDoc(
          doc(db, COLLECTIONS.CONVERSATIONS, rawPhone),
          {
            contactPhone: rawPhone,
            contactName: contactName || rawPhone,
            lastMessage: message,
            lastMessageTimestamp: serverTimestamp(),
            unreadCount: 0,
            unidade: profile?.unidade || "",
            sentiment,
          },
          { merge: true },
        );
      } catch (err) {
        console.error("Error logging message to CRM:", err);
      }

      // Automatic Status Transition Logic upon message sent
      try {
        const phonesMatch = (p1?: string, p2?: string): boolean => {
          if (!p1 || !p2) return false;
          const c1 = p1.replace(/\D/g, "");
          const c2 = p2.replace(/\D/g, "");
          if (c1 === c2) return true;
          const s1 = c1.startsWith("55")
            ? c1.substring(2)
            : c1.startsWith("0")
              ? c1.substring(1)
              : c1;
          const s2 = c2.startsWith("55")
            ? c2.substring(2)
            : c2.startsWith("0")
              ? c2.substring(1)
              : c2;
          if (s1 === s2) return true;
          if (s1.length >= 8 && s2.length >= 8) {
            const last8_1 = s1.slice(-8);
            const last8_2 = s2.slice(-8);
            const ddd1 = s1.substring(0, 2);
            const ddd2 = s2.substring(0, 2);
            if (last8_1 === last8_2 && ddd1 === ddd2) return true;
          }
          return false;
        };

        const matchedLeads = leads.filter((item) =>
          phonesMatch(item.telefone, telefone),
        );
        const matchedBases = bases.filter((item) =>
          phonesMatch(item.telefone, telefone),
        );
        const matchedBasesRenovacao = basesRenovacao.filter((item) =>
          phonesMatch(item.telefone, telefone),
        );
        const matchedFiesProuni = fiesProuni.filter((item) =>
          phonesMatch(item.telefone, telefone),
        );

        const existsInGap = gap.some((g) => {
          if (phonesMatch(g.telefone, telefone)) return true;
          const matchedCpf =
            matchedLeads.find((l) => l.cpf)?.cpf ||
            matchedBases.find((b) => b.cpf)?.cpf ||
            matchedBasesRenovacao.find((br) => br.cpf)?.cpf ||
            matchedFiesProuni.find((fp) => fp.cpf)?.cpf;
          if (matchedCpf && g.cpf) {
            const c1 = matchedCpf.replace(/\D/g, "");
            const c2 = g.cpf.replace(/\D/g, "");
            if (c1 && c1 === c2) return true;
          }
          return false;
        });

        // 1. Process matched LEADS
        for (const lead of matchedLeads) {
          if (existsInGap) {
            if (lead.status !== "Convertido") {
              await updateDoc(doc(db, COLLECTIONS.LEADS, lead.id), {
                status: "Convertido",
              });
            }
          } else if (lead.status.toLowerCase() === "pendente") {
            await updateDoc(doc(db, COLLECTIONS.LEADS, lead.id), {
              status: "Sem retorno",
            });
          }
        }

        // 2. Process matched BASES
        for (const entry of matchedBases) {
          if (existsInGap) {
            if (entry.status !== "Convertido") {
              await updateDoc(doc(db, COLLECTIONS.BASES, entry.id), {
                status: "Convertido",
              });
            }
          } else if (entry.status.toLowerCase() === "pendente") {
            await updateDoc(doc(db, COLLECTIONS.BASES, entry.id), {
              status: "Sem retorno",
            });
          }
        }

        // 3. Process matched BASES_RENOVACAO
        for (const entry of matchedBasesRenovacao) {
          if (existsInGap) {
            if (entry.status !== "Convertido") {
              await updateDoc(doc(db, COLLECTIONS.BASES_RENOVACAO, entry.id), {
                status: "Convertido",
              });
            }
          } else if (entry.status.toLowerCase() === "pendente") {
            await updateDoc(doc(db, COLLECTIONS.BASES_RENOVACAO, entry.id), {
              status: "Sem retorno",
            });
          }
        }

        // 4. Process matched FIES_PROUNI
        for (const entry of matchedFiesProuni) {
          if (existsInGap) {
            if (entry.status !== "Convertido") {
              await updateDoc(doc(db, COLLECTIONS.FIES_PROUNI, entry.id), {
                status: "Convertido",
              });
            }
          } else if (
            entry.status &&
            entry.status.toLowerCase() === "pendente"
          ) {
            await updateDoc(doc(db, COLLECTIONS.FIES_PROUNI, entry.id), {
              status: "Sem retorno",
            });
          }
        }

        let tipoContato = "outro";
        let baseName = "";
        if (matchedLeads.length > 0) {
          tipoContato = "leads";
        } else if (matchedBases.length > 0) {
          tipoContato = "bases";
          baseName = matchedBases[0].nomeBase;
        } else if (matchedBasesRenovacao.length > 0) {
          tipoContato = "bases_renovacao";
          baseName = matchedBasesRenovacao[0].nomeBase;
        } else if (matchedFiesProuni.length > 0) {
          tipoContato = "fies_prouni";
        } else if (existsInGap) {
          tipoContato = "gap";
        }

        await addDoc(collection(db, COLLECTIONS.BOT_REPORTS), {
          userId: profile?.uid || "unknown",
          userName: profile?.nome || "UsuÃ¡rio Desconhecido",
          userRole: profile?.role || "unknown",
          telefone,
          tipoContato,
          baseName,
          sentAt: serverTimestamp(),
        });
      } catch (statusErr: any) {
        console.error(
          "[Auto Status Update] Failed to update statuses or log report:",
          statusErr,
        );
      }
    } catch (err: any) {
      showToast(`Erro ao enviar mensagem: ${err.message}`, "error");
    }
  };

  const sendSilentWhatsApp = async (telefone: string, message: string) => {
    const currentBotNumber = profile?.botNumber;
    let safeBotNumber = currentBotNumber
      ? currentBotNumber.replace(/\D/g, "")
      : "";

    const isUserBotOnline =
      safeBotNumber && (botStatuses as any)[safeBotNumber]?.status === "online";

    if (!isUserBotOnline) {
      const firstOnlineBot = Object.entries(botStatuses).find(
        ([_, info]) => (info as any)?.status === "online",
      )?.[0];
      if (firstOnlineBot) {
        safeBotNumber = firstOnlineBot;
      } else if (!safeBotNumber) {
        return;
      }
    }

    let rawPhone = telefone.replace(/\D/g, "");
    if (rawPhone.startsWith("0")) rawPhone = rawPhone.substring(1);
    if (rawPhone.length === 10 || rawPhone.length === 11) {
      rawPhone = `55${rawPhone}`;
    }

    try {
      const isTargetBot = safeBotNumber === "5524993346717";
      const finalMessage = isTargetBot
        ? message +
          "\n\nPor favor nÃ£o responder nesse whatsapp. Pois ele Ã© apenas um numero de assistÃªncia de envio."
        : message;

      await callBotApi("/api/send", {
        method: "POST",
        body: {
          botNumber: safeBotNumber,
          number: rawPhone,
          message: finalMessage,
          force: true,
          manual: true,
        },
      });
    } catch (err) {
      console.error(err);
    }
  };

  const handleMassSendBotMessages = async (
    messages: { telefone: string; message: string; nome?: string }[],
  ) => {
    if (massSendProgress.active) {
      showToast("JÃ¡ existe um envio em massa em andamento.", "error");
      return;
    }

    if (messages.length === 0) return;
    if (
      !window.confirm(
        `Deseja iniciar o envio em massa via bot para ${messages.length} contatos?`,
      )
    )
      return;

    massSendControlRef.current = { paused: false, cancelled: false };
    setIsMassSendPaused(false);

    setMassSendProgress({
      total: messages.length,
      sent: 0,
      active: true,
      info: "Iniciando...",
    });

    const waitWithCheck = async (seconds: number, labelPrefix: string) => {
      for (let s = 0; s < seconds; s++) {
        if (massSendControlRef.current.cancelled) return;
        while (
          massSendControlRef.current.paused &&
          !massSendControlRef.current.cancelled
        ) {
          setMassSendProgress((prev) => ({
            ...prev,
            info: `RobÃ´ Pausado... (${prev.sent}/${messages.length})`,
          }));
          await new Promise((resolve) => setTimeout(resolve, 500));
        }
        if (massSendControlRef.current.cancelled) return;
        const remaining = seconds - s;
        setMassSendProgress((prev) => ({
          ...prev,
          info: `${labelPrefix} (${remaining}s restantes)... (${prev.sent}/${messages.length})`,
        }));
        await new Promise((resolve) => setTimeout(resolve, 1000));
      }
    };

    let sentCount = 0;
    for (let i = 0; i < messages.length; i++) {
      if (massSendControlRef.current.cancelled) {
        break;
      }

      while (
        massSendControlRef.current.paused &&
        !massSendControlRef.current.cancelled
      ) {
        setMassSendProgress((prev) => ({
          ...prev,
          info: `RobÃ´ Pausado... (${sentCount}/${messages.length})`,
        }));
        await new Promise((resolve) => setTimeout(resolve, 500));
      }

      if (massSendControlRef.current.cancelled) {
        break;
      }

      if (i > 0) {
        if (sentCount % 5 === 0) {
          await waitWithCheck(120, "Pausa de 2 min");
        } else {
          await waitWithCheck(30, "Aguardando cooldown");
        }
      }

      if (massSendControlRef.current.cancelled) {
        break;
      }

      while (
        massSendControlRef.current.paused &&
        !massSendControlRef.current.cancelled
      ) {
        setMassSendProgress((prev) => ({
          ...prev,
          info: `RobÃ´ Pausado... (${sentCount}/${messages.length})`,
        }));
        await new Promise((resolve) => setTimeout(resolve, 500));
      }

      if (massSendControlRef.current.cancelled) {
        break;
      }

      setMassSendProgress((prev) => ({
        ...prev,
        sent: sentCount,
        info: `Enviando... (${sentCount + 1}/${messages.length})`,
      }));

      try {
        await handleSendBotMessage(
          messages[i].telefone,
          messages[i].message,
          messages[i].nome,
        );
      } catch (e) {
        console.error("Error sending bot message in mass: ", e);
      }
      sentCount++;
      setMassSendProgress((prev) => ({
        ...prev,
        sent: sentCount,
      }));
    }

    const wasCancelled = massSendControlRef.current.cancelled;
    setMassSendProgress({ total: 0, sent: 0, active: false, info: "" });
    setIsMassSendPaused(false);

    if (wasCancelled) {
      showToast("Envio em massa cancelado pelo usuÃ¡rio.", "error");
    } else {
      showToast("Envio em massa concluÃ­do!", "success");
    }
  };

  // Subscribe to Analysis Schemes
  useEffect(() => {
    const q = collection(db, COLLECTIONS.CRESCIMENTO_ANUAL);
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const list = snapshot.docs.map((doc) => ({
        id: doc.id,
        ...doc.data(),
      })) as AnalysisScheme[];
      setAnalysisSchemes(list);
    }, (err) => {
      console.log("Crescimento Anual snapshot error:", err);
    });
    return () => unsubscribe();
  }, []);

  const handleSaveAnalysisScheme = async (scheme: Partial<AnalysisScheme>) => {
    try {
      if (scheme.id) {
        const { id, ...data } = scheme;
        await updateDoc(doc(db, COLLECTIONS.CRESCIMENTO_ANUAL, id), {
          ...data,
          updatedAt: serverTimestamp(),
        });
        showToast("AnÃ¡lise salva com sucesso!");
      } else {
        await addDoc(collection(db, COLLECTIONS.CRESCIMENTO_ANUAL), {
          ...scheme,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        showToast("AnÃ¡lise criada com sucesso!");
      }
    } catch (err: any) {
      console.error("Error saving analysis scheme:", err);
      showToast("Erro ao salvar anÃ¡lise.", "error");
    }
  };

  const handleDeleteAnalysisScheme = async (id: string) => {
    if (window.confirm("Deseja excluir esta anÃ¡lise?")) {
      try {
        await deleteDoc(doc(db, COLLECTIONS.CRESCIMENTO_ANUAL, id));
        showToast("AnÃ¡lise excluÃ­da.");
      } catch (err: any) {
        console.error("Error deleting analysis scheme:", err);
        showToast("Erro ao excluir anÃ¡lise.", "error");
      }
    }
  };

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (user) => {
      if (user) {
        try {
          // 1. Try to get profile by UID
          let userDoc = await getDoc(doc(db, COLLECTIONS.USERS, user.uid));

          if (!userDoc.exists()) {
            // 2. If not found by UID, try to find by email (for pre-registered users)
            const q = query(
              collection(db, COLLECTIONS.USERS),
              where("email", "==", user.email),
            );
            const querySnap = await getDocs(q);

            if (!querySnap.empty) {
              // Found by email, use this document
              const existingDoc = querySnap.docs[0];
              const data = existingDoc.data();

              // If the document ID is not the UID, we should ideally migrate it
              // but for now we'll just use it. Wait, if we use it, rules might fail
              // because rules expect path/.../users/{uid}.
              // So we MUST migrate it to a document with UID as ID.
              await setDoc(doc(db, COLLECTIONS.USERS, user.uid), {
                ...data,
                uid: user.uid,
                updatedAt: serverTimestamp(),
              });

              // Delete the old document if it had a different ID
              if (existingDoc.id !== user.uid) {
                try {
                  await deleteDoc(doc(db, COLLECTIONS.USERS, existingDoc.id));
                } catch (e) {
                  console.warn(
                    "Could not delete old user document, likely due to rules. Skipping.",
                    e,
                  );
                }
              }

              userDoc = await getDoc(doc(db, COLLECTIONS.USERS, user.uid));
            } else {
              // 3. Create default profile if not exists at all
              let role = ROLES.PROMOTOR;
              let servidor: "principal" | "comercial" = "principal";
              let name = user.email!.split("@")[0];

              if (user.displayName) {
                const parts = user.displayName.split("|");
                name = parts[0] || name;
                if (parts.length > 1 && parts[1] === "comercial") {
                  servidor = "comercial";
                  role = "Promotor/rua" as any;
                }
              }

              if (
                user.email === "marcos.teixeira@estacio.br" ||
                user.email === "canaldonutri@gmail.com"
              ) {
                role = ROLES.ADMIN_MASTER;
              } else {
                const allUsers = await getDocs(
                  query(collection(db, COLLECTIONS.USERS), limit(1)),
                );
                if (allUsers.empty) {
                  role = (
                    servidor === "comercial"
                      ? "Gerente Comercial (Comercial)"
                      : ROLES.LIDER_FDV
                  ) as any;
                }
              }

              const newProfile = {
                uid: user.uid,
                email: user.email!,
                name,
                role,
                servidor,
                mustChangePassword: false, // Default for self-signup
                createdAt: serverTimestamp(),
                dashboardWidgets: { stats: true, links: true, planner: true },
              };
              await setDoc(doc(db, COLLECTIONS.USERS, user.uid), newProfile);
              userDoc = await getDoc(doc(db, COLLECTIONS.USERS, user.uid));
            }
          }

          if (userDoc.exists()) {
            const data = userDoc.data() as UserProfile;
            if (
              data.email === "marcos.teixeira@estacio.br" ||
              data.email === "canaldonutri@gmail.com"
            ) {
              data.role = ROLES.ADMIN_MASTER;
            }
            setProfile({ uid: user.uid, ...data } as UserProfile);
          }
          setUser(user);
        } catch (error: any) {
          console.error("Error fetching/creating profile details:", {
            code: error.code,
            message: error.message,
            stack: error.stack,
          });
          showToast(`Erro ao carregar perfil: ${error.message}`, "error");
          setUser(null);
          setProfile(null);
        }
      } else {
        setUser(null);
        setProfile(null);
      }
      setLoading(false);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!user) return;

    // Listeners for users require auth
    let unsubUsers = () => {};
    if (user && profile) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let usersQuery = query(collection(db, COLLECTIONS.USERS));
      if (isRestricted) {
        usersQuery = query(
          usersQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubUsers = onSnapshot(
        usersQuery,
        (snap) => {
          setUsers(
            snap.docs.map((d) => ({ uid: d.id, ...d.data() }) as UserProfile),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.USERS),
      );
    }

    let unsubPlanner = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubPlanner = onSnapshot(
        collection(db, COLLECTIONS.PLANNER),
        (snap) => {
          setPlanner(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as PlannerTask),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.PLANNER),
      );
    }

    let unsubLinks = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubLinks = onSnapshot(
        collection(db, COLLECTIONS.LINKS),
        (snap) => {
          setLinks(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as LinkUtil),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.LINKS),
      );
    }

    let unsubSalesContacts = () => {};
    let unsubLeads = () => {};
    if (profile) {
      let leadsQuery;
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      if (
        [
          ROLES.ADMIN_MASTER,
          ROLES.LIDER_FDV,
          ROLES.SALA_MATRICULA,
          ROLES.QG,
        ].includes(profile.role)
      ) {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          orderBy("createdAt", "desc"),
        );
      } else if (profile.role === ROLES.GESTOR_UNIDADE) {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          where("unidade", "==", profile.unidade || ""),
          orderBy("createdAt", "desc"),
        );
      } else if (profile.role === ROLES.GESTOR_COMERCIAL_COMERCIAL) {
        // Gerente Comercial (Comercial) ver everything in Comercial
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          where("servidor", "==", "comercial"),
          orderBy("createdAt", "desc"),
        );
      } else if (profile.role === ROLES.FDV_COMERCIAL) {
        // FDV (Comercial) sees their own leads or those from their linked promontors.
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          or(
            where("promotorId", "==", user!.uid),
            where("linkadoA", "==", user!.uid),
          ),
          orderBy("createdAt", "desc"),
        );
      } else if (profile.role === ROLES.FDV) {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          or(
            where("promotorId", "==", user!.uid),
            where("linkadoA", "==", user!.uid),
          ),
          orderBy("createdAt", "desc"),
        );
      } else if (profile.role === ROLES.GESTOR_COMERCIAL) {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          or(
            where("promotorId", "==", user!.uid),
            where("promotorRole", "in", [ROLES.PROMOTOR, ROLES.FDV]),
          ),
          orderBy("createdAt", "desc"),
        );
      } else if (
        profile.role === ROLES.PROMOTOR ||
        profile.role === ROLES.PROMOTOR_RUA
      ) {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          where("promotorId", "==", user!.uid),
          orderBy("createdAt", "desc"),
        );
      } else {
        leadsQuery = query(
          collection(db, COLLECTIONS.LEADS),
          where("promotorId", "==", "none"),
          orderBy("createdAt", "desc"),
        );
      }

      if (isRestricted) {
        if (
          profile.role === ROLES.FDV ||
          profile.role === ROLES.FDV_COMERCIAL
        ) {
          // Already restricted by promotorId/linkadoA above, but we keep unit filter to be safe or bypass it.
          // The user said ONLY what they or linked promotor filled.
          // If we add the unit filter, it might exclude their own leads if they are in a different unit (unlikely).
          // But to be strict with "SÃ“ PODERÃ VE", we keep the current query which is already restricted to UID.
        } else {
          leadsQuery = query(
            leadsQuery,
            where("unidade", "==", profile.unidade || "Matriz"),
          );
        }
      }

      unsubLeads = onSnapshot(
        leadsQuery,
        (snap) => {
          setLeads(snap.docs.map((d) => ({ id: d.id, ...d.data() }) as Lead));
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.LEADS),
      );
      
      unsubSalesContacts = onSnapshot(
        query(collection(db, COLLECTIONS.SALES_CONTACTS), orderBy("createdAt", "desc")),
        (snap) => {
          setSalesContacts(snap.docs.map((d) => ({ id: d.id, ...d.data() }) as SalesContact));
        },
        (err) => console.error("Error loading sales contacts:", err)
      );
    }

    let unsubBases = () => {};
    if (profile && VIEW_PERMISSIONS.bases.includes(profile.role)) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let basesQuery;
      if (isRestricted) {
        if (
          profile.role === ROLES.FDV ||
          profile.role === ROLES.FDV_COMERCIAL
        ) {
          basesQuery = query(
            collection(db, COLLECTIONS.BASES),
            or(
              where("promotorId", "==", user!.uid),
              where("linkadoA", "==", user!.uid),
            ),
            orderBy("createdAt", "desc"),
          );
        } else {
          basesQuery = query(
            collection(db, COLLECTIONS.BASES),
            where("unidade", "==", profile.unidade || "Matriz"),
            orderBy("createdAt", "desc"),
          );
        }
      } else {
        basesQuery = query(
          collection(db, COLLECTIONS.BASES),
          orderBy("createdAt", "desc"),
        );
      }

      unsubBases = onSnapshot(
        basesQuery,
        (snap) => {
          setBases(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as BaseEntry),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.BASES),
      );
    }

    let unsubGap = () => {};
    if (profile && VIEW_PERMISSIONS.gap.includes(profile.role)) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let gapQuery = query(
        collection(db, COLLECTIONS.GAP),
        orderBy("createdAt", "desc"),
      );
      if (isRestricted) {
        gapQuery = query(
          gapQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubGap = onSnapshot(
        gapQuery,
        (snap) => {
          setGap(snap.docs.map((d) => ({ id: d.id, ...d.data() }) as GapEntry));
        },
        (err) => handleFirestoreError(err, OperationType.LIST, COLLECTIONS.GAP),
      );
    }

    let unsubIsencoes = () => {};
    let unsubSolicitacoesManutencao = () => {};
    if (profile && VIEW_PERMISSIONS.isencoes.includes(profile.role)) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let isencoesQuery = query(
        collection(db, COLLECTIONS.ISENCOES),
        orderBy("createdAt", "desc"),
      );
      if (isRestricted) {
        isencoesQuery = query(
          isencoesQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubIsencoes = onSnapshot(
        isencoesQuery,
        (snap) => {
          setIsencoes(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as IsencaoEntry),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.ISENCOES),
      );

      unsubSolicitacoesManutencao = onSnapshot(
        collection(db, COLLECTIONS.SOLICITACOES_MANUTENCAO),
        (snap) => {
          setSolicitacoesManutencao(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as SolicitacaoManutencao),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.SOLICITACOES_MANUTENCAO),
      );
    }

    let unsubPedidosCursos = () => {};
    if (
      profile &&
      (VIEW_PERMISSIONS.historico.includes(profile.role) ||
        VIEW_PERMISSIONS.relatorios.includes(profile.role))
    ) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let pcQuery = query(
        collection(db, COLLECTIONS.PEDIDO_CURSOS),
        orderBy("createdAt", "desc"),
      );
      if (isRestricted) {
        pcQuery = query(
          pcQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubPedidosCursos = onSnapshot(
        pcQuery,
        (snap) => {
          setPedidosCursos(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as PedidoCursoEntry,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.PEDIDO_CURSOS,
          ),
      );
    }

    let unsubFiesProuni = () => {};
    let unsubFiesProuniVagas = () => {};
    if (profile && VIEW_PERMISSIONS.fiesProuni.includes(profile.role)) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        profile.role !== ROLES.SSA &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let fpQuery = query(
        collection(db, COLLECTIONS.FIES_PROUNI),
        orderBy("createdAt", "desc"),
      );
      let fpvQuery = query(
        collection(db, COLLECTIONS.FIES_PROUNI_VAGAS),
        orderBy("createdAt", "desc"),
      );

      if (isRestricted) {
        fpQuery = query(
          fpQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
        fpvQuery = query(
          fpvQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubFiesProuni = onSnapshot(
        fpQuery,
        (snap) => {
          setFiesProuni(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as FiesProuniEntry,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.FIES_PROUNI,
          ),
      );
      unsubFiesProuniVagas = onSnapshot(
        fpvQuery,
        (snap) => {
          setFiesProuniVagas(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as FiesProuniVaga),
          );
        },
        (err) => console.error("Error fetching FIES_PROUNI_VAGAS:", err),
      );
    }

    let unsubCampanhas = () => {};
    if (profile && VIEW_PERMISSIONS.campanhas.includes(profile.role)) {
      unsubCampanhas = onSnapshot(
        collection(db, COLLECTIONS.CAMPANHAS),
        (snap) => {
          setCampanhas(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as Campanha),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.CAMPANHAS),
      );
    }

    let unsubBomDia = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubBomDia = onSnapshot(
        collection(db, COLLECTIONS.BOM_DIA),
        (snap) => {
          setBomDia(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as BomDiaCaptacao),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.BOM_DIA),
      );
    }

    let unsubForecast = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubForecast = onSnapshot(
        collection(db, COLLECTIONS.FORECAST),
        (snap) => {
          setForecast(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as ForecastCaptacao,
            ),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.FORECAST),
      );
    }

    let unsubMetaDia = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubMetaDia = onSnapshot(
        collection(db, COLLECTIONS.META_DIA),
        (snap) => {
          setMetaDia(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as MetaDia),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.META_DIA),
      );
    }

    let unsubMetaSM = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubMetaSM = onSnapshot(
        collection(db, COLLECTIONS.META_SM),
        (snap) => {
          setMetaSM(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as MetaSM),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.META_SM),
      );
    }

    let unsubMetaCursos = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubMetaCursos = onSnapshot(
        collection(db, COLLECTIONS.META_CURSOS),
        (snap) => {
          setMetaCursos(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as MetaCurso),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.META_CURSOS),
      );
    }

    let unsubQgLigacoes = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubQgLigacoes = onSnapshot(
        collection(db, COLLECTIONS.QG_LIGACOES),
        (snap) => {
          setQgLigacoes(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as QgLigacao),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.QG_LIGACOES,
          ),
      );
    }

    let unsubPeriodos = () => {};
    if (profile && VIEW_PERMISSIONS.dashboard.includes(profile.role)) {
      unsubPeriodos = onSnapshot(
        collection(db, COLLECTIONS.PERIODO_CAPTACAO),
        (snap) => {
          setPeriodos(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as PeriodoCaptacao,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.PERIODO_CAPTACAO,
          ),
      );
    }

    let unsubCalendario = () => {};
    if (
      profile &&
      (VIEW_PERMISSIONS.calendario.includes(profile.role) ||
        VIEW_PERMISSIONS.controlePagamentos.includes(profile.role) ||
        canView("controlePagamentos"))
    ) {
      const isRestricted =
        profile.role !== ROLES.ADMIN_MASTER && profile.role !== ROLES.FINANCEIRO &&
        profile.role !== ROLES.GESTOR_COMERCIAL &&
        profile.role !== ROLES.GESTOR_COMERCIAL_COMERCIAL &&
        profile.role !== ROLES.LIDER_FDV &&
        !["canaldonutri@gmail.com", "marcos.teixeira@estacio.br"].includes(
          user?.email || "",
        );

      let calendarioQuery;
      if (
        [
          ROLES.ADMIN_MASTER,
          ROLES.LIDER_FDV,
          ROLES.SALA_MATRICULA,
          ROLES.GESTOR_UNIDADE,
          ROLES.GESTOR_COMERCIAL,
          ROLES.FINANCEIRO,
          ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
        ].includes(profile.role)
      ) {
        calendarioQuery = query(
          collection(db, COLLECTIONS.CALENDARIO_ACOES),
          orderBy("createdAt", "desc"),
        );
      } else if (
        profile.role === ROLES.FDV ||
        profile.role === ROLES.FDV_COMERCIAL
      ) {
        calendarioQuery = query(
          collection(db, COLLECTIONS.CALENDARIO_ACOES),
          or(
            where("creatorId", "==", user!.uid),
            where("creatorRole", "==", ROLES.PROMOTOR),
            where("creatorRole", "==", ROLES.PROMOTOR_RUA),
            where("colaboradorId", "==", user!.uid),
            where("colaboradoresIds", "array-contains", user!.uid),
          ),
          orderBy("createdAt", "desc"),
        );
      } else if (
        profile.role === ROLES.PROMOTOR ||
        profile.role === ROLES.PROMOTOR_RUA
      ) {
        calendarioQuery = query(
          collection(db, COLLECTIONS.CALENDARIO_ACOES),
          or(
            where("creatorId", "==", user!.uid),
            where("colaboradorId", "==", user!.uid),
            where("promotoresSelecionados", "array-contains", user!.uid),
          ),
          orderBy("createdAt", "desc"),
        );
      } else {
        calendarioQuery = query(
          collection(db, COLLECTIONS.CALENDARIO_ACOES),
          where("creatorId", "==", "none"),
          orderBy("createdAt", "desc"),
        );
      }

      if (isRestricted) {
        calendarioQuery = query(
          calendarioQuery,
          where("unidade", "==", profile.unidade || "Matriz"),
        );
      }

      unsubCalendario = onSnapshot(
        calendarioQuery,
        (snap) => {
          setCalendarioAcoes(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as CalendarioAcao),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.CALENDARIO_ACOES,
          ),
      );
    }

    let unsubEmpresas = () => {};
    if (profile && VIEW_PERMISSIONS.empresas.includes(profile.role)) {
      let empresasQuery = query(collection(db, COLLECTIONS.EMPRESAS_PARCEIRAS));

      const isRestricted = ![
        ROLES.ADMIN_MASTER,
        ROLES.GESTOR_COMERCIAL,
        ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
        ROLES.FINANCEIRO,
      ].includes(profile.role);

      if (isRestricted) {
        if (profile.role === ROLES.GESTOR_UNIDADE) {
          empresasQuery = query(
            empresasQuery,
            where(
              "unidadesVinculadas",
              "array-contains",
              profile.unidade || "",
            ),
          );
        } else if (
          profile.role === ROLES.FDV ||
          profile.role === ROLES.FDV_COMERCIAL
        ) {
          empresasQuery = query(
            empresasQuery,
            or(
              where(
                "unidadesVinculadas",
                "array-contains",
                profile.unidade || "",
              ),
              where("consultorId", "==", user!.uid),
              where("creatorId", "==", user!.uid),
            ),
          );
        }
      }

      unsubEmpresas = onSnapshot(
        empresasQuery,
        (snap) => {
          setEmpresasParceiras(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as EmpresaParceira,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.EMPRESAS_PARCEIRAS,
          ),
      );
    }

    let unsubControleConcorrencia = () => {};
    if (
      profile &&
      VIEW_PERMISSIONS.controleConcorrencia.includes(profile.role)
    ) {
      unsubControleConcorrencia = onSnapshot(
        collection(db, COLLECTIONS.CONTROLE_CONCORRENCIA),
        (snap) => {
          setControleConcorrencia(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as ControleConcorrencia,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.CONTROLE_CONCORRENCIA,
          ),
      );
    }

    let unsubWhatsApp = () => {};
    if (user) {
      unsubWhatsApp = onSnapshot(
        collection(db, COLLECTIONS.WHATSAPP_MESSAGES),
        (snap) => {
          setWhatsappMessages(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as WhatsAppMessage,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.WHATSAPP_MESSAGES,
          ),
      );
    }

    let unsubMapao = () => {};
    if (profile && VIEW_PERMISSIONS.mapao.includes(profile.role)) {
      unsubMapao = onSnapshot(
        collection(db, COLLECTIONS.MAPAO_ACADEMICO),
        (snap) => {
          setMapao(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as MapaoAcademicoEntry,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.MAPAO_ACADEMICO,
          ),
      );
    }

    let unsubBasesDisparo = () => {};
    if (profile && VIEW_PERMISSIONS.basesDisparo.includes(profile.role)) {
      unsubBasesDisparo = onSnapshot(
        collection(db, COLLECTIONS.BASES_DISPARO),
        (snap) => {
          setBasesDisparo(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as BaseDisparoEntry,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.BASES_DISPARO,
          ),
      );
    }

    let unsubBasesRenovacao = () => {};
    if (profile && VIEW_PERMISSIONS.basesRenovacao.includes(profile.role)) {
      unsubBasesRenovacao = onSnapshot(
        collection(db, COLLECTIONS.BASES_RENOVACAO),
        (snap) => {
          setBasesRenovacao(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as BaseEntry),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.BASES_RENOVACAO,
          ),
      );
    }

    let unsubCursos = () => {};
    if (profile && VIEW_PERMISSIONS.cursos.includes(profile.role)) {
      unsubCursos = onSnapshot(
        collection(db, COLLECTIONS.CURSOS),
        (snap) => {
          setCursos(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as CursoDisponivel,
            ),
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.LIST, COLLECTIONS.CURSOS),
      );
    }

    let unsubInsumosPedidos = () => {};
    let unsubInsumosEstoque = () => {};
    if (profile && VIEW_PERMISSIONS.controleInsumos.includes(profile.role)) {
      unsubInsumosPedidos = onSnapshot(
        collection(db, COLLECTIONS.INSUMOS_PEDIDOS),
        (snap) => {
          setInsumosPedidos(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as InsumoPedido),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.INSUMOS_PEDIDOS,
          ),
      );

      unsubInsumosEstoque = onSnapshot(
        collection(db, COLLECTIONS.INSUMOS_ESTOQUE),
        (snap) => {
          setInsumosEstoque(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as InsumoEstoque),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.INSUMOS_ESTOQUE,
          ),
      );
    }

    let unsubInsumosPedidosComercial = () => {};
    let unsubInsumosEstoqueComercial = () => {};
    let unsubInsumosBaixas = () => {};
    if (
      profile &&
      VIEW_PERMISSIONS.controleInsumosComercial.includes(profile.role)
    ) {
      const isGerenteOrAdmin =
        profile.role === ROLES.ADMIN_MASTER ||
        profile.role === "Admin Master" ||
        profile.role === "Gerente Comercial (Comercial)" ||
        (profile.role === "Gestor Comercial" || profile.role === "Regional");

      const qPedidosComercial = isGerenteOrAdmin
        ? collection(db, COLLECTIONS.INSUMOS_PEDIDOS_COMERCIAL)
        : query(
            collection(db, COLLECTIONS.INSUMOS_PEDIDOS_COMERCIAL),
            where("solicitanteId", "==", profile.uid),
          );

      const qEstoqueComercial = isGerenteOrAdmin
        ? collection(db, COLLECTIONS.INSUMOS_ESTOQUE_COMERCIAL)
        : query(
            collection(db, COLLECTIONS.INSUMOS_ESTOQUE_COMERCIAL),
            where("ownerId", "==", profile.uid),
          );

      unsubInsumosPedidosComercial = onSnapshot(
        qPedidosComercial,
        (snap) => {
          setInsumosPedidosComercial(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as InsumoPedidoComercial,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.INSUMOS_PEDIDOS_COMERCIAL,
          ),
      );

      unsubInsumosEstoqueComercial = onSnapshot(
        qEstoqueComercial,
        (snap) => {
          setInsumosEstoqueComercial(
            snap.docs.map(
              (d) => ({ id: d.id, ...d.data() }) as InsumoEstoqueComercial,
            ),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.INSUMOS_ESTOQUE_COMERCIAL,
          ),
      );

      unsubInsumosBaixas = onSnapshot(
        collection(db, COLLECTIONS.INSUMOS_BAIXAS),
        (snap) => {
          setInsumosBaixas(
            snap.docs.map((d) => ({ id: d.id, ...d.data() }) as InsumoBaixa),
          );
        },
        (err) =>
          handleFirestoreError(
            err,
            OperationType.LIST,
            COLLECTIONS.INSUMOS_BAIXAS,
          ),
      );
    }

    const unsubLigacoes = onSnapshot(
      collection(db, COLLECTIONS.CONTROLE_LIGACOES),
      (snap) => {
        setLigacoes(
          snap.docs.map((d) => ({ id: d.id, ...d.data() }) as Ligacao),
        );
      },
      (err) =>
        handleFirestoreError(
          err,
          OperationType.LIST,
          COLLECTIONS.CONTROLE_LIGACOES,
        ),
    );

    return () => {
      unsubUsers();
      unsubPlanner();
      unsubLinks();
      unsubLeads();
      unsubBases();
      unsubGap();
      unsubIsencoes();
      unsubSolicitacoesManutencao();
      unsubPedidosCursos();
      unsubFiesProuni();
      unsubFiesProuniVagas();
      unsubCampanhas();
      unsubBomDia();
      unsubForecast();
      unsubMetaDia();
      unsubMetaSM();
      unsubMetaCursos();
      unsubQgLigacoes();
      unsubPeriodos();
      unsubCalendario();
      unsubEmpresas();
      unsubWhatsApp();
      unsubMapao();
      unsubBasesDisparo();
      unsubBasesRenovacao();
      unsubCursos();
      unsubControleConcorrencia();
      unsubInsumosPedidos();
      unsubInsumosEstoque();
      unsubInsumosPedidosComercial();
      unsubInsumosEstoqueComercial();
      unsubInsumosBaixas();
      unsubLigacoes();
    };
  }, [user, profile]);

  useEffect(() => {
    const unsubBotConfig = onSnapshot(
      doc(db, COLLECTIONS.BOT_CONFIG, "main"),
      (snap) => {
        if (snap.exists()) {
          setBotConfig({ id: snap.id, ...snap.data() } as BotConfig);
        } else {
          setBotConfig({ url: "", active: false });
        }
      },
      (err) => {
        console.warn("Could not load botConfig publicly:", err);
      },
    );
    return () => unsubBotConfig();
  }, []);

  useEffect(() => {
    // Test connection to Firestore as per instructions
    const testConnection = async () => {
      try {
        const { getDocFromServer, doc } = await import("firebase/firestore");
        await getDocFromServer(
          doc(db, COLLECTIONS.BOT_CONFIG, "connection_test"),
        );
        console.log("Firestore connection test: OK");
      } catch (err) {
        console.warn(
          "Firestore connection test check (expected error if doc doesn't exist):",
          err,
        );
      }
    };
    testConnection();
  }, []);

  useEffect(() => {
    let intervalId: NodeJS.Timeout;

    const checkBotStatus = async () => {
      try {
        const data = await callBotApi("/api/status");
        if (data && data.bots) {
          setBotStatuses(data.bots);
        }
      } catch (e: any) {
        console.debug("Bot check fail via proxy:", e.message);
      }
    };

    checkBotStatus();
    intervalId = setInterval(checkBotStatus, 3000);
    return () => clearInterval(intervalId);
  }, [botConfig.url]);

  const knownLeadsRef = React.useRef<Set<string> | null>(null);
  const knownCampanhasRef = React.useRef<Set<string> | null>(null);

  useEffect(() => {
    if (!profile) return;
    if (
      profile.role !== ROLES.LIDER_FDV &&
      profile.role !== ROLES.SALA_MATRICULA
    )
      return;

    if (knownLeadsRef.current === null) {
      knownLeadsRef.current = new Set(leads.map((l) => l.id!));
      return;
    }

    let hasNew = false;
    leads.forEach((l) => {
      if (!knownLeadsRef.current!.has(l.id!)) {
        knownLeadsRef.current!.add(l.id!);
        hasNew = true;
      }
    });

    if (hasNew) {
      showPopup("Novo Lead!", "Um novo lead foi adicionado no HistÃ³rico.");
    }
  }, [leads, profile]);

  useEffect(() => {
    if (!profile) return;
    if (
      profile.role !== ROLES.LIDER_FDV &&
      profile.role !== ROLES.SALA_MATRICULA
    )
      return;

    if (knownCampanhasRef.current === null) {
      knownCampanhasRef.current = new Set(campanhas.map((c) => c.id!));
      return;
    }

    let hasNew = false;
    campanhas.forEach((c) => {
      if (!knownCampanhasRef.current!.has(c.id!)) {
        knownCampanhasRef.current!.add(c.id!);
        hasNew = true;
      }
    });

    if (hasNew) {
      showPopup("Nova Campanha!", "Uma nova campanha foi adicionada.");
    }
  }, [campanhas, profile]);

  useEffect(() => {
    if (profile && !canView(currentView)) {
      const availableViews = [
        "dashboard",
        "cadastro",
        "historico",
        "bases",
        "gap",
        "fiesProuni",
        "mapao",
        "cursos",
        "basesDisparo",
        "campanhas",
        "calendario",
        "empresas",
        "calculo",
        "emailMarketing",
        "admin",
        "controlePagamentos",
      ];
      const firstAvailable = availableViews.find((v) => canView(v));
      if (firstAvailable) {
        setCurrentView(firstAvailable);
      }
    }
  }, [profile, currentView]);

  const handleSaveLigacao = async (ligacao: Partial<Ligacao>) => {
    try {
      await addDoc(collection(db, COLLECTIONS.CONTROLE_LIGACOES), {
        ...ligacao,
        createdAt: serverTimestamp(),
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, COLLECTIONS.CONTROLE_LIGACOES);
      throw err;
    }
  };

  if (loading) {
    return (
      <div className="min-h-screen bg-[#01112c] flex items-center justify-center">
        <motion.div
          animate={{ rotate: 360 }}
          transition={{ repeat: Infinity, duration: 1, ease: "linear" }}
          className="w-12 h-12 border-4 border-blue-600 border-t-transparent rounded-full"
        />
      </div>
    );
  }

  const searchParams = new URLSearchParams(window.location.search);
  const publicFormId = searchParams.get("formId");

  if (publicFormId) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col justify-between">
        <AnimatePresence>
          {toast && (
            <Toast
              message={toast.message}
              type={toast.type}
              onClose={() => setToast(null)}
            />
          )}
        </AnimatePresence>
        <PublicCustomForm onToast={showToast} />
      </div>
    );
  }

  if (currentView === "pedido-insumos") {
    return (
      <div className="min-h-screen bg-[#01112c] flex flex-col justify-between">
        <AnimatePresence>
          {toast && (
            <Toast
              message={toast.message}
              type={toast.type}
              onClose={() => setToast(null)}
            />
          )}
        </AnimatePresence>
        <PublicInsumoForm onToast={showToast} />
      </div>
    );
  }

  if (currentView === "manutencao-publica") {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col justify-between">
        <AnimatePresence>
          {toast && (
            <Toast
              message={toast.message}
              type={toast.type}
              onClose={() => setToast(null)}
            />
          )}
        </AnimatePresence>
        <PublicMaintenanceForm />
      </div>
    );
  }

  if (currentView === "desconto") {
    return (
      <div className="min-h-screen bg-[#01112c] flex flex-col justify-between">
        <AnimatePresence>
          {toast && (
            <Toast
              message={toast.message}
              type={toast.type}
              onClose={() => setToast(null)}
            />
          )}
        </AnimatePresence>
        <PublicRegistrationForm onToast={showToast} />
      </div>
    );
  }

  if (currentView === "pedido-curso") {
    return (
      <div className="min-h-screen bg-[#01112c] flex flex-col justify-between">
        <AnimatePresence>
          {toast && (
            <Toast
              message={toast.message}
              type={toast.type}
              onClose={() => setToast(null)}
            />
          )}
        </AnimatePresence>
        <PublicPedidoCursoForm onToast={showToast} />
      </div>
    );
  }

  if (!user) {
    return <AuthScreen onToast={showToast} botConfig={botConfig} />;
  }

  if (profile?.blocked) {
    return (
      <div className="min-h-screen bg-[#01112c] flex items-center justify-center p-4">
        <div className="bg-white p-8 rounded-3xl shadow-xl border border-rose-100 text-center max-w-md">
          <XCircle size={64} className="text-rose-500 mx-auto mb-4" />
          <h2 className="text-2xl font-bold text-slate-900">
            Acesso Bloqueado
          </h2>
          <p className="text-slate-500 mt-2">
            Sua conta foi suspensa. Entre em contato com o administrador para
            mais informaÃ§Ãµes.
          </p>
          <button
            onClick={() => signOut(auth)}
            className="mt-6 w-full bg-slate-900 text-white py-3 rounded-xl font-bold hover:bg-slate-800 transition-all"
          >
            Sair
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#01112c] flex">
      <AnimatePresence>
        {toast && (
          <Toast
            message={toast.message}
            type={toast.type}
            onClose={() => setToast(null)}
          />
        )}
      </AnimatePresence>

      <AnimatePresence>
        {activePopup && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[200] flex items-center justify-center p-4">
            <motion.div
              initial={{ scale: 0.95, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.95, opacity: 0 }}
              className="bg-white p-6 md:p-8 rounded-3xl shadow-xl border border-slate-100 max-w-sm w-full text-center relative"
            >
              <button
                onClick={() => setActivePopup(null)}
                className="absolute top-4 right-4 text-slate-400 hover:text-slate-600 transition-colors"
              >
                <X size={20} />
              </button>
              <div className="mx-auto w-16 h-16 bg-blue-100 rounded-full flex items-center justify-center mb-4 border-4 border-blue-50">
                <Bell size={32} className="text-blue-600" />
              </div>
              <h3 className="text-xl font-bold text-slate-900 mb-2">
                {activePopup.title}
              </h3>
              <p className="text-sm text-slate-600 mb-6">
                {activePopup.message}
              </p>
              <button
                onClick={() => setActivePopup(null)}
                className="w-full bg-blue-600 text-white font-bold py-3 rounded-xl hover:bg-blue-700 transition shadow-lg shadow-blue-200"
              >
                Ciente
              </button>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {massSendProgress.active && (
          <motion.div
            initial={{ y: 100, opacity: 0 }}
            animate={{ y: 0, opacity: 1 }}
            exit={{ y: 100, opacity: 0 }}
            className="fixed bottom-6 left-1/2 -translate-x-1/2 bg-white px-6 py-4 rounded-2xl shadow-2xl border border-slate-200 z-[300] flex flex-col items-center gap-2 max-w-sm w-[90%]"
          >
            <div className="flex items-center gap-3 w-full">
              <div className="p-2 bg-blue-100 text-blue-600 rounded-full animate-pulse">
                <Bot size={20} />
              </div>
              <div className="flex-1">
                <h4 className="font-bold text-slate-800 text-sm">
                  Disparo em Massa (Bot)
                </h4>
                <p className="text-xs text-slate-500">
                  {massSendProgress.info}
                </p>
              </div>
              <div className="font-bold text-blue-600">
                {(
                  (massSendProgress.sent / (massSendProgress.total || 1)) *
                  100
                ).toFixed(0)}
                %
              </div>
            </div>
            <div className="w-full bg-slate-100 rounded-full h-2 mt-2 overflow-hidden">
              <div
                className="bg-blue-600 h-2 rounded-full transition-all duration-300"
                style={{
                  width: `${(massSendProgress.sent / (massSendProgress.total || 1)) * 100}%`,
                }}
              />
            </div>

            <div className="flex gap-2 w-full mt-2">
              <button
                type="button"
                onClick={() => {
                  const newPaused = !isMassSendPaused;
                  massSendControlRef.current.paused = newPaused;
                  setIsMassSendPaused(newPaused);
                  showToast(newPaused ? "RobÃ´ pausado!" : "RobÃ´ retomado!");
                }}
                className={`flex-1 flex items-center justify-center gap-1.5 py-1.5 px-3 rounded-xl text-xs font-bold transition-all border ${
                  isMassSendPaused
                    ? "bg-emerald-50 text-emerald-700 border-emerald-200 hover:bg-emerald-100"
                    : "bg-amber-50 text-amber-700 border-amber-200 hover:bg-amber-100"
                }`}
              >
                {isMassSendPaused ? (
                  <>
                    <Play size={14} /> Retomar
                  </>
                ) : (
                  <>
                    <Pause size={14} /> Pausar
                  </>
                )}
              </button>
              <button
                type="button"
                onClick={() => {
                  if (
                    window.confirm(
                      "Deseja realmente cancelar o envio em massa?",
                    )
                  ) {
                    massSendControlRef.current.cancelled = true;
                    massSendControlRef.current.paused = false;
                    setIsMassSendPaused(false);
                    showToast("Cancelando envio em massa...");
                  }
                }}
                className="bg-rose-50 text-rose-700 border border-rose-200 hover:bg-rose-100 py-1.5 px-3 rounded-xl text-xs font-bold transition-all flex items-center justify-center gap-1.5"
              >
                <X size={14} /> Cancelar
              </button>
            </div>
          </motion.div>
        )}
      </AnimatePresence>

      {profile?.mustChangePassword && (
        <PasswordChangeModal
          onComplete={async () => {
            try {
              if (user) {
                await updateDoc(doc(db, COLLECTIONS.USERS, user.uid), {
                  mustChangePassword: false,
                  updatedAt: serverTimestamp(),
                });
                setProfile((prev) =>
                  prev ? { ...prev, mustChangePassword: false } : null,
                );
                showToast("Senha atualizada com sucesso!");
              }
            } catch (err: any) {
              showToast("Erro ao atualizar status do perfil.", "error");
            }
          }}
        />
      )}

      <AnimatePresence>
        {isProfileModalOpen && profile && (
          <ProfileModal
            isOpen={isProfileModalOpen}
            onClose={() => setIsProfileModalOpen(false)}
            profile={profile}
            setProfile={setProfile}
            botConfig={botConfig}
            botStatuses={botStatuses}
            onToast={showToast}
          />
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showInjectModal && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[9999]"
          >
            <motion.div
              initial={{ scale: 0.9, opacity: 0, y: 20 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.9, opacity: 0, y: 20 }}
              className="bg-white rounded-3xl shadow-2xl w-full max-w-lg overflow-hidden"
            >
              <div className="bg-blue-600 p-6 text-white flex justify-between items-center">
                <div className="flex items-center gap-3">
                  <div className="bg-white/20 p-2 rounded-xl">
                    <MessageSquare size={24} />
                  </div>
                  <div>
                    <h3 className="text-xl font-bold leading-none">Conectar via InjeÃ§Ã£o</h3>
                    <p className="text-blue-100 text-[10px] mt-1 font-medium">MODO AVANÃ‡ADO / ANTI-BLOQUEIO</p>
                  </div>
                </div>
                <button
                  onClick={() => setShowInjectModal(false)}
                  className="hover:bg-white/20 p-2 rounded-full transition-colors"
                >
                  <X size={20} />
                </button>
              </div>
              
              <div className="p-6 space-y-4 max-h-[70vh] overflow-y-auto custom-scrollbar">
                <div className="bg-amber-50 border border-amber-200 p-4 rounded-2xl text-[11px] text-amber-800 leading-relaxed shadow-sm">
                  <p className="font-bold flex items-center gap-2 mb-2 text-amber-900">
                    <AlertCircle size={14} />
                    COMO USAR (SOP):
                  </p>
                  <ol className="list-decimal ml-4 space-y-2">
                    <li>Abra o <strong>WhatsApp Web oficial</strong> em uma aba anÃ´nima do Chrome.</li>
                    <li>FaÃ§a o login normal pelo celular (QR Code ou NÃºmero).</li>
                    <li>Com o WhatsApp aberto, clique na extensÃ£o <strong>PESK Linker</strong> e copie o JSON.</li>
                    <li>Cole o cÃ³digo abaixo e clique em Injetar.</li>
                    <li><strong>IMPORTANTE:</strong> Feche a aba do WhatsApp Web imediatamente apÃ³s o sucesso.</li>
                  </ol>
                </div>
                
                <div>
                  <label className="block text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1.5 ml-1">NÃºmero do Bot</label>
                  <div className="relative">
                    <div className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400">
                      <Hash size={16} />
                    </div>
                    <input 
                      type="text" 
                      value={injectBotNumber} 
                      onChange={e => setInjectBotNumber(e.target.value.replace(/\D/g, ''))}
                      className="w-full bg-slate-50 border border-slate-200 pl-10 pr-4 py-3 rounded-2xl focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all text-sm font-bold"
                      placeholder="5524999999999"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1.5 ml-1">Dados da SessÃ£o (JSON)</label>
                  <textarea 
                    rows={6}
                    value={injectSessionData} 
                    onChange={e => setInjectSessionData(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 px-4 py-3 rounded-2xl focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all font-mono text-[10px] resize-none"
                    placeholder='Cole aqui o JSON gerado pela extensÃ£o...'
                  />
                </div>

                <button
                  onClick={async () => {
                    if (!injectBotNumber || !injectSessionData) {
                      showToast("Por favor, preencha o nÃºmero e cole o JSON.", "error");
                      return;
                    }
                    try {
                      let sessionDataObj;
                      try {
                        sessionDataObj = JSON.parse(injectSessionData);
                      } catch (e) {
                        showToast("JSON invÃ¡lido! Copie novamente da extensÃ£o.", "error");
                        return;
                      }

                      await callBotApi("/api/inject", {
                        method: "POST",
                        body: { 
                          botNumber: injectBotNumber,
                          sessionData: sessionDataObj
                        }
                      });
                      
                      showToast("Sucesso! SessÃ£o injetada. O bot estÃ¡ iniciando...", "success");
                      setShowInjectModal(false);
                      setInjectSessionData("");
                      
                      // Refresh status after injection
                      setTimeout(async () => {
                        try {
                          const data = await callBotApi("/api/status");
                          if (data && data.bots) setBotStatuses(data.bots);
                        } catch (e) {}
                      }, 4000);
                    } catch (err: any) {
                      showToast(`Erro na injeÃ§Ã£o: ${err.message}`, "error");
                    }
                  }}
                  className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-4 rounded-2xl shadow-lg shadow-blue-600/20 transition-all flex items-center justify-center gap-2 group"
                >
                  <span>Injetar SessÃ£o e Conectar</span>
                  <ChevronRight size={18} className="group-hover:translate-x-1 transition-transform" />
                </button>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>

      {/* Sidebar */}
      <aside
        className={cn(
          "fixed inset-y-0 left-0 z-40 w-64 bg-[#011a3c] border-r border-[#092e5c] transform transition-transform duration-300 ease-in-out lg:translate-x-0 lg:static lg:inset-0",
          isSidebarOpen ? "translate-x-0" : "-translate-x-full",
        )}
      >
        <div className="h-full flex flex-col">
          <div className="p-6 flex items-center space-x-3">
            {botConfig?.loginLogo ? (
              <img
                src={botConfig.loginLogo}
                alt="Logo"
                className="w-full max-h-12 object-contain drop-shadow-md"
                referrerPolicy="no-referrer"
              />
            ) : (
              <>
                <div className="w-10 h-10 bg-blue-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-blue-500/20">
                  <TrendingUp size={24} />
                </div>
                <h1 className="text-xl font-bold text-white tracking-tight">
                  GestÃ£o Oeste pro
                </h1>
              </>
            )}
          </div>

          <nav className="flex-1 px-4 space-y-1 overflow-y-auto pr-2">
            {[
              { id: "dashboard", label: "Rotina", icon: LayoutDashboard },
              { id: "relatorios", label: "RelatÃ³rios", icon: BarChart3 },
              { id: "cadastro", label: "Novo Lead", icon: UserPlus },
              { id: "historico", label: "HistÃ³rico", icon: History },
              { id: "crm", label: "CRM WhatsApp", icon: MessageSquare },
              { id: "bases", label: "Bases", icon: Database },
              { id: "gap", label: "GAP AcadÃªmico", icon: GraduationCap },
              {
                id: "isencoes",
                label: "Acompanhamento de IsenÃ§Ãµes",
                icon: ShieldCheck,
              },
              { id: "fiesProuni", label: "Fies/Prouni", icon: FileText },
              { id: "mapao", label: "MapÃ£o AcadÃªmico", icon: MapPin },
              { id: "cursos", label: "Cursos DisponÃ­veis", icon: BookOpen },
              { id: "basesDisparo", label: "Bases de Disparo", icon: Globe },
              { id: "basesRenovacao", label: "Base LÃ­quida", icon: Database },
              { id: "campanhas", label: "Campanhas", icon: Megaphone },
              { id: "calendario", label: "Plano de AÃ§Ã£o", icon: Calendar },
              { id: "empresas", label: "Empresas Parceiras", icon: Building2 },
              {
                id: "controleConcorrencia",
                label: "Controle de ConcorrÃªncia",
                icon: Target,
              },
              { id: "controleLigacoes", label: "Controle de LigaÃ§Ãµes", icon: Phone },
              { id: "evasao", label: "EvasÃ£o", icon: UserMinus },
              {
                id: "calculo",
                label: "CÃ¡lculo de RemuneraÃ§Ã£o",
                icon: Calculator,
              },
              {
                id: "controlePagamentos",
                label: "Controle de Pagamentos",
                icon: Coins,
              },
              {
                id: "solicitacaoManutencao",
                label: "SolicitaÃ§Ã£o de ManutenÃ§Ã£o",
                icon: Wrench,
              },
              {
                id: "controleInsumos",
                label: "Controle de Insumos",
                icon: Boxes,
              },
              {
                id: "controleInsumosComercial",
                label: "Controle de Insumos (Comercial)",
                icon: Boxes,
              },
              {
                id: "emailMarketing",
                label: "Envio de e-mail Marketing",
                icon: Mail,
              },
              { id: "admin", label: "AdministraÃ§Ã£o", icon: Settings },
            ].map(
              (item) =>
                canView(item.id) && (
                  <button
                    key={item.id}
                    onClick={() => {
                      setCurrentView(item.id);
                      setIsSidebarOpen(false);
                    }}
                    className={cn(
                      "w-full flex items-center space-x-3 px-4 py-3 rounded-xl text-sm font-semibold transition-all",
                      currentView === item.id
                        ? "bg-blue-500/10 text-white"
                        : "text-slate-400 hover:bg-[#082a5c] hover:text-white",
                    )}
                  >
                    <item.icon size={20} />
                    <span>{item.label}</span>
                  </button>
                ),
            )}
          </nav>

          <div className="p-4 border-t border-[#092e5c]">
            <div className="bg-[#082a5c]/50 p-4 rounded-2xl mb-4">
              <p className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-1">
                UsuÃ¡rio
              </p>
              <p className="text-sm font-bold text-white truncate">
                {profile?.name}
              </p>
              <span className="inline-block mt-1 px-2 py-0.5 bg-blue-500/20 text-blue-400 text-[10px] font-bold rounded-full">
                {profile?.role}
              </span>
            </div>

            <div className="space-y-1">
              <button
                onClick={async () => {
                  if (user?.email) {
                    try {
                      await sendPasswordResetEmail(auth, user.email);
                      showToast("E-mail de redefiniÃ§Ã£o enviado!");
                    } catch (err: any) {
                      showToast("Erro ao enviar e-mail.", "error");
                    }
                  }
                }}
                className="w-full flex items-center space-x-3 px-4 py-3 rounded-xl text-sm font-semibold text-slate-400 hover:bg-[#082a5c] hover:text-white transition-all"
              >
                <KeyRound size={20} />
                <span>Trocar Senha</span>
              </button>

              <button
                onClick={() => signOut(auth)}
                className="w-full flex items-center space-x-3 px-4 py-3 rounded-xl text-sm font-semibold text-rose-400 hover:bg-rose-500/10 transition-all"
              >
                <LogOut size={20} />
                <span>Sair do Sistema</span>
              </button>
            </div>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
        <header className="h-16 bg-[#011a3c] border-b border-[#092e5c] flex items-center justify-between px-4 lg:px-8 shrink-0">
          <button
            onClick={() => setIsSidebarOpen(true)}
            className="lg:hidden p-2 text-slate-400 hover:bg-[#082a5c] rounded-lg"
          >
            <Menu size={24} />
          </button>
          <div className="flex-1 lg:flex-none flex items-center space-x-3 flex-wrap gap-y-1">
            <h2 className="text-lg font-bold text-white capitalize ml-2 lg:ml-0">
              {currentView.replace("-", " ")}
            </h2>
            <span className="px-2.5 py-1 bg-gradient-to-r from-blue-600 to-sky-500 text-white text-[10px] font-extrabold rounded-md shadow-sm uppercase tracking-wider">
              Servidor:{" "}
              {localStorage.getItem("servidor_selected") === "comercial"
                ? "Comercial"
                : "SM"}
            </span>
            {isOnline ? (
              <span className="flex items-center space-x-1.5 px-2.5 py-1 bg-emerald-500/10 text-emerald-400 text-[10px] font-extrabold rounded-md border border-emerald-500/20 shadow-sm uppercase tracking-wider">
                <span className="w-1.5 h-1.5 bg-emerald-400 rounded-full animate-pulse"></span>
                <span>Online / Sincronizado</span>
              </span>
            ) : (
              <span className="flex items-center space-x-1.5 px-2.5 py-1 bg-amber-500/10 text-amber-400 text-[10px] font-extrabold rounded-md border border-amber-500/20 shadow-sm uppercase tracking-wider animate-pulse">
                <span className="w-1.5 h-1.5 bg-amber-400 rounded-full"></span>
                <span>Sem ConexÃ£o (Modo Cache Offline)</span>
              </span>
            )}
          </div>
          <div className="flex items-center space-x-4">
            <div className="hidden md:flex items-center space-x-2 text-sm text-slate-400">
              <Calendar size={16} />
              <span>{new Date().toLocaleDateString("pt-BR")}</span>
            </div>
            <button
              onClick={() => setIsProfileModalOpen(true)}
              className="flex items-center space-x-1.5 bg-[#082a5c]/50 hover:bg-[#082a5c] text-white px-3 py-1.5 rounded-xl border border-[#092e5c] text-sm font-semibold transition-all active:scale-95 cursor-pointer"
            >
              <UserIcon size={15} className="text-slate-300" />
              <span>Perfil</span>
            </button>
          </div>
        </header>

        <div className="flex-1 overflow-y-auto p-4 lg:p-8">
          <AnimatePresence mode="wait">
            <motion.div
              key={currentView}
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              transition={{ duration: 0.2 }}
            >
              {currentView === "dashboard" && (
                <DashboardView
                  leads={leads}
                  planner={[...planner]}
                  links={links}
                  profile={profile!}
                  onToast={showToast}
                  campanhas={campanhas}
                  bomDia={bomDia}
                  forecast={forecast}
                  periodos={periodos}
                  metaDia={metaDia}
                  metaSM={metaSM}
                  metaCursos={metaCursos}
                  qgLigacoes={qgLigacoes}
                  users={users}
                />
              )}
              {currentView === "relatorios" && (
                <RelatoriosView
                  leads={leads}
                  bases={bases}
                  fiesProuni={fiesProuni}
                  calendarioAcoes={calendarioAcoes}
                  pedidosCursos={pedidosCursos}
                  empresasParceiras={empresasParceiras}
                  insumosPedidos={insumosPedidos}
                  insumosEstoque={insumosEstoque}
                  insumosBaixas={insumosBaixas}
                  isencoes={isencoes}
                  metaDia={metaDia}
                  metaSM={metaSM}
                  metaCursos={metaCursos}
                  ligacoes={ligacoes}
                  solicitacoesManutencao={solicitacoesManutencao}
                  salesContacts={salesContacts}
                  analysisSchemes={analysisSchemes}
                  profile={profile!}
                  onToast={showToast}
                />
              )}
              {currentView === "cadastro" && (
                <CadastroView
                  onToast={showToast}
                  profile={profile!}
                  calendarioAcoes={calendarioAcoes}
                  uniqueUnidades={uniqueUnidades}
                />
              )}
              {currentView === "historico" && (
                <HistoricoView
                  leads={leads}
                  profile={profile!}
                  onToast={showToast}
                  users={users}
                  whatsappMessages={whatsappMessages}
                  botConfig={botConfig}
                  onSendBot={handleSendBotMessage}
                  onMassSendBot={handleMassSendBotMessages}
                  gap={gap}
                  basesRenovacao={basesRenovacao}
                  calendarioAcoes={calendarioAcoes}
                  pedidosCursos={pedidosCursos}
                />
              )}
              {currentView === "crm" && (
                ["Admin Master", "LÃ­der/FDV"].includes(profile?.role || "") ? (
                  <CRMView
                    leads={leads}
                    bases={bases}
                    fiesProuni={fiesProuni}
                    gap={gap}
                    profile={profile!}
                    onSendBot={handleSendBotMessage}
                    onToast={showToast}
                  />
                ) : (
                  <div className="p-12 text-center bg-white rounded-3xl border border-slate-100 shadow-sm max-w-2xl mx-auto mt-10">
                    <div className="w-20 h-20 bg-slate-50 text-slate-300 rounded-full flex items-center justify-center mx-auto mb-6">
                      <MessageSquare size={40} />
                    </div>
                    <h3 className="text-2xl font-bold text-slate-800">Acesso Restrito</h3>
                    <p className="text-slate-500 mt-3 text-lg">A aba CRM estÃ¡ disponÃ­vel apenas para Perfis LÃ­der/FDV e Administradores enquanto estiver em fase de testes.</p>
                    <button 
                      onClick={() => setCurrentView('dashboard')}
                      className="mt-8 bg-blue-600 text-white px-8 py-3 rounded-xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-500/20"
                    >
                      Voltar ao InÃ­cio
                    </button>
                  </div>
                )
              )}
              {currentView === "bases" && (
                <BasesView
                  bases={bases}
                  profile={profile!}
                  onToast={showToast}
                  whatsappMessages={whatsappMessages}
                  botConfig={botConfig}
                  onSendBot={handleSendBotMessage}
                  onMassSendBot={handleMassSendBotMessages}
                  gap={gap}
                  basesRenovacao={basesRenovacao}
                />
              )}
              {currentView === "gap" && (
                <GapView
                  gap={gap}
                  onToast={showToast}
                  profile={profile}
                  whatsappMessages={whatsappMessages}
                  botConfig={botConfig}
                  onSendBot={handleSendBotMessage}
                  onMassSendBot={handleMassSendBotMessages}
                  calendarioAcoes={calendarioAcoes}
                />
              )}
              {currentView === "isencoes" && (
                <IsencoesView
                  isencoes={isencoes}
                  gap={gap}
                  onToast={showToast}
                  profile={profile!}
                />
              )}
              {currentView === "fiesProuni" && (
                <FiesProuniView
                  data={fiesProuni}
                  vagas={fiesProuniVagas}
                  onToast={showToast}
                  profile={profile!}
                  whatsappMessages={whatsappMessages}
                  periodos={periodos}
                  botConfig={botConfig}
                  onSendBot={handleSendBotMessage}
                  onMassSendBot={handleMassSendBotMessages}
                />
              )}
              {currentView === "mapao" && (
                <MapaoAcademicoView
                  mapao={mapao}
                  onToast={showToast}
                  profile={profile!}
                />
              )}
              {currentView === "cursos" && (
                <CursosDisponiveisView
                  cursos={cursos}
                  onToast={showToast}
                  profile={profile!}
                />
              )}
              {currentView === "basesDisparo" && (
                <BasesDisparoView bases={basesDisparo} onToast={showToast} />
              )}
              {currentView === "basesRenovacao" && (
                <BasesRenovacaoView
                  bases={basesRenovacao}
                  onToast={showToast}
                  profile={profile}
                  whatsappMessages={whatsappMessages}
                  botConfig={botConfig}
                  onSendBot={handleSendBotMessage}
                  onMassSendBot={handleMassSendBotMessages}
                />
              )}
              {currentView === "campanhas" && (
                <CampanhasView campanhas={campanhas} onToast={showToast} />
              )}
              {currentView === "calculo" && <CalculoRemuneracaoView />}
              {currentView === "emailMarketing" && (
                <EmailMarketingView onToast={showToast} />
              )}
              {currentView === "controlePagamentos" && (
                <ControlePagamentosView
                  calendarioAcoes={calendarioAcoes}
                  users={users}
                  onToast={showToast}
                  profile={profile}
                />
              )}
              {currentView === "solicitacaoManutencao" && (
                <SolicitacoesManutencaoView
                  profile={profile}
                  onToast={showToast}
                  users={users}
                />
              )}
              {currentView === "controleInsumos" && (
                <ControleInsumosView
                  pedidos={insumosPedidos}
                  estoque={insumosEstoque}
                  profile={profile!}
                  onToast={showToast}
                  botConfig={botConfig}
                />
              )}
              {currentView === "controleInsumosComercial" && (
                <ControleInsumosComercialView
                  pedidos={insumosPedidosComercial}
                  estoque={insumosEstoqueComercial}
                  profile={profile!}
                  onToast={showToast}
                  botConfig={botConfig}
                />
              )}
              {currentView === "calendario" && (
                <CalendarioAcoesView
                  data={calendarioAcoes}
                  onToast={showToast}
                  profile={profile!}
                  initialData={initialActionData}
                  onClearInitialData={() => setInitialActionData(null)}
                  users={users}
                  callBotApi={callBotApi}
                  leads={leads}
                  gap={gap}
                  onSendWhatsApp={sendAppWhatsApp}
                />
              )}
              {currentView === "empresas" && (
                <EmpresasParceirasView
                  data={empresasParceiras}
                  leads={leads}
                  acoes={calendarioAcoes}
                  onToast={showToast}
                  cursos={cursos}
                  users={users}
                  onSendWhatsApp={sendAppWhatsApp}
                  botConfig={botConfig}
                  uniqueUnidades={uniqueUnidades}
                  profile={profile!}
                  onGenerateAction={(empresa) => {
                    setInitialActionData({
                      nome: `AÃ§Ã£o na empresa ${empresa.nome}`,
                      local: empresa.endereco,
                      observacao: `ResponsÃ¡vel: ${empresa.responsavel}\nTelefone: ${empresa.telefone}`,
                    });
                    setCurrentView("calendario");
                  }}
                />
              )}
              {currentView === "controleConcorrencia" && (
                <ControleConcorrenciaView
                  data={controleConcorrencia}
                  onToast={showToast}
                />
              )}
              {currentView === "controleLigacoes" && (
              <ControleLigacoesView
                leads={leads}
                bases={bases}
                acoes={calendarioAcoes}
                ligacoes={ligacoes}
                fiesProuni={fiesProuni}
                gap={gap}
                profile={profile!}
                onSaveLigacao={handleSaveLigacao}
                onToast={showToast}
              />
            )}

            {currentView === "evasao" && (
                <EvasaoView profile={profile} onToast={showToast} />
              )}
              {currentView === "admin" && (
                <AdminView
                  profile={profile}
                  users={users}
                  links={links}
                  onToast={showToast}
                  leads={leads}
                  bases={bases}
                  gap={gap}
                  planner={[...planner]}
                  campanhas={campanhas}
                  bomDia={bomDia}
                  forecast={forecast}
                  periodos={periodos}
                  whatsappMessages={whatsappMessages}
                  activeWhatsappTemplates={activeWhatsappTemplates}
                  setActiveWhatsappTemplates={setActiveWhatsappTemplates}
                  empresasParceiras={empresasParceiras}
                  botConfig={botConfig}
                  botStatuses={botStatuses}
                  setBotStatuses={setBotStatuses}
                  callBotApi={callBotApi}
                  metaDia={metaDia}
                  metaSM={metaSM}
                  metaCursos={metaCursos}
                  qgLigacoes={qgLigacoes}
                  cursos={cursos}
                  uniqueUnidades={uniqueUnidades}
                  analysisSchemes={analysisSchemes}
                  onSaveAnalysisScheme={handleSaveAnalysisScheme}
                  onDeleteAnalysisScheme={handleDeleteAnalysisScheme}
                  setShowInjectModal={setShowInjectModal}
                />
              )}
            </motion.div>
          </AnimatePresence>

          <footer className="mt-12 py-6 border-t border-slate-200 text-center">
            <p className="text-sm text-slate-500 font-medium">
              Sistema Criado por{" "}
              <span className="font-bold text-slate-900">Agencia Argo's</span> -
              <a
                href={getWhatsAppUrl(
                  "24992777019",
                  "Gostaria de realizar um orÃ§amento para um sistema",
                )}
                target="_blank"
                rel="noopener noreferrer"
                className="ml-1 text-blue-600 hover:underline font-bold"
              >
                Telefone: (24) 99277-7019
              </a>
            </p>
          </footer>
        </div>
      </main>

      {/* Mobile Sidebar Overlay */}
      {isSidebarOpen && (
        <div
          className="fixed inset-0 bg-slate-900/50 z-30 lg:hidden backdrop-blur-sm"
          onClick={() => setIsSidebarOpen(false)}
        />
      )}
    </div>
  );
}

// --- View Components ---

function AvisosView() {
  return null;
}

function AuthScreen({
  onToast,
  botConfig,
}: {
  onToast: (m: string, t?: "success" | "error") => void;
  botConfig?: BotConfig;
}) {
  const [isLogin, setIsLogin] = useState(true);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [name, setName] = useState("");
  const [servidor, setServidor] = useState<"principal" | "comercial">(
    (localStorage.getItem("servidor_selected") as "principal" | "comercial") ||
      "principal",
  );
  const [loading, setLoading] = useState(false);

  const [deferredPrompt, setDeferredPrompt] = useState<any>(null);
  const [showInstallGuide, setShowInstallGuide] = useState(false);
  const [showApkModal, setShowApkModal] = useState(false);
  const [isAppInstalled, setIsAppInstalled] = useState(false);

  useEffect(() => {
    if (typeof window === "undefined") return;
    const isStandalone =
      window.matchMedia("(display-mode: standalone)").matches ||
      (window.navigator as any).standalone ||
      document.referrer.includes("android-app://");
    setIsAppInstalled(isStandalone);

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e);
    };

    window.addEventListener("beforeinstallprompt", handleBeforeInstallPrompt);
    return () => {
      window.removeEventListener(
        "beforeinstallprompt",
        handleBeforeInstallPrompt,
      );
    };
  }, []);

  const handleInstallClick = () => {
    if (deferredPrompt) {
      deferredPrompt.prompt();
      deferredPrompt.userChoice.then((choiceResult: { outcome: string }) => {
        if (choiceResult.outcome === "accepted") {
          console.log("User accepted the PWA install prompt");
          setIsAppInstalled(true);
        }
        setDeferredPrompt(null);
      });
    } else {
      setShowInstallGuide((prev) => !prev);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    if (!isLogin && password.length < 6) {
      onToast("A senha deve ter pelo menos 6 caracteres.", "error");
      setLoading(false);
      return;
    }
    try {
      if (isLogin) {
        try {
          // Attempt login on the CURRENTLY SELECTED server
          await signInWithEmailAndPassword(auth, email, password);
        } catch (err: any) {
          // If user login fails with invalid credentials or user not found,
          // let's check programmatically if the credentials are valid on the OTHER server!
          const isUserNotFound =
            err.code === "auth/user-not-found" ||
            err.code === "auth/invalid-credential";
          if (isUserNotFound) {
            const currentSelected = servidor;
            const alternativeServer =
              currentSelected === "principal" ? "comercial" : "principal";

            // Build the alternative config
            const altConfig =
              alternativeServer === "comercial"
                ? firebaseConfigComercial
                : firebaseConfigPrincipal;

            // Resolve alternative app
            let altApp;
            try {
              altApp = getApp("alternative_login_check");
            } catch {
              altApp = initializeApp(altConfig, "alternative_login_check");
            }
            const altAuth = getAuth(altApp);

            try {
              // Attempt login on the ALTERNATIVE server
              await signInWithEmailAndPassword(altAuth, email, password);
              // SUCCESS on the other server! Let's update localStorage and reload to apply the active configuration
              localStorage.setItem("servidor_selected", alternativeServer);
              onToast(
                `Login bem sucedido! Redirecionando para o Servidor ${alternativeServer === "principal" ? "Principal" : "Comercial"}...`,
                "success",
              );
              setTimeout(() => {
                window.location.reload();
              }, 1200);
              return;
            } catch (altErr) {
              // Failed on both servers, throw the original authentication error
              throw err;
            }
          } else {
            throw err;
          }
        }
      } else {
        const userCred = await createUserWithEmailAndPassword(
          auth,
          email,
          password,
        );
        // Pack the chosen servidor into displayName so App.tsx can extract it
        await updateProfile(userCred.user, {
          displayName: `${name}|${servidor}`,
        });
        onToast("Conta criada com sucesso!");
      }
    } catch (err: any) {
      console.error("Auth error details (AuthScreen):", {
        code: err.code,
        message: err.message,
        stack: err.stack,
      });
      let friendlyMessage = err.message;
      if (
        err.code === "auth/user-not-found" ||
        err.code === "auth/invalid-credential"
      ) {
        friendlyMessage =
          "E-mail ou senha invÃ¡lidos em ambos os servidores (Principal / Comercial).";
      } else if (err.code === "auth/wrong-password") {
        friendlyMessage = "Senha incorreta.";
      }
      onToast(`Erro: ${friendlyMessage}`, "error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-[#011430] flex flex-col md:flex-row relative overflow-hidden font-sans text-white">
      {/* Absolute Ambient Background Lights */}
      <div className="absolute top-0 right-0 w-[500px] h-[500px] rounded-full bg-blue-500/15 blur-[120px] pointer-events-none z-0" />
      <div className="absolute bottom-0 left-0 w-[500px] h-[500px] rounded-full bg-cyan-500/10 blur-[130px] pointer-events-none z-0" />

      {/* LEFT COLUMN: Login panel container */}
      <div className="w-full md:w-[42%] lg:w-[38%] xl:w-[34%] bg-[#011a3c] border-r border-[#092e5c] p-8 sm:p-12 md:p-16 flex flex-col justify-between relative z-10 shadow-2xl min-h-screen">
        <div className="my-auto space-y-8">
          <div>
            {botConfig?.loginLogo ? (
              <div className="mb-6 flex">
                <img
                  src={botConfig.loginLogo}
                  alt="Logo"
                  className="max-h-32 w-full object-contain drop-shadow-lg"
                  referrerPolicy="no-referrer"
                />
              </div>
            ) : (
              <>
                <div className="w-16 h-16 bg-gradient-to-tr from-sky-500 to-blue-600 rounded-2xl flex items-center justify-center text-white shadow-lg shadow-sky-500/20 mb-6">
                  <TrendingUp size={32} />
                </div>
                <h2 className="text-3xl font-extrabold text-white tracking-tight">
                  GestÃ£o Oeste pro
                </h2>
              </>
            )}
            <p className="text-slate-400 mt-2 text-sm">
              {isLogin
                ? "Bem-vindo de volta! Insira suas credenciais:"
                : "Preencha os dados e crie sua conta agora:"}
            </p>
          </div>

          {/* Servidor Selector (Principal vs Comercial) */}
          <div className="flex bg-[#032554] p-1.5 rounded-2xl border border-[#0b3c7c] shadow-inner">
            <button
              type="button"
              onClick={() => {
                if (servidor !== "principal") {
                  localStorage.setItem("servidor_selected", "principal");
                  window.location.reload();
                }
              }}
              className={`flex-1 py-3 text-xs font-extrabold rounded-xl transition-all cursor-pointer ${servidor === "principal" ? "bg-gradient-to-r from-sky-500 to-blue-600 text-white shadow shadow-sky-500/20" : "text-slate-400 hover:text-white"}`}
            >
              Principal
            </button>
            <button
              type="button"
              onClick={() => {
                if (servidor !== "comercial") {
                  localStorage.setItem("servidor_selected", "comercial");
                  window.location.reload();
                }
              }}
              className={`flex-1 py-3 text-xs font-extrabold rounded-xl transition-all cursor-pointer ${servidor === "comercial" ? "bg-gradient-to-r from-sky-500 to-blue-600 text-white shadow shadow-sky-500/20" : "text-slate-400 hover:text-white"}`}
            >
              Comercial
            </button>
          </div>

          {/* Alerta de ConfiguraÃ§Ã£o se os projetos forem idÃªnticos no modo Principal */}
          {servidor === "principal" &&
            firebaseConfigPrincipal.apiKey === "AIzaSyBexxjzDAuNSgY90rlVqpz4AQZDE-QwSG4" && (
              <div className="p-3 bg-amber-500/10 border border-amber-500/20 rounded-xl text-amber-200 text-[10px] font-bold leading-relaxed flex items-start gap-2 animate-pulse">
                <AlertCircle size={14} className="flex-shrink-0 mt-0.5" />
                <p>
                  O servidor Principal estÃ¡ usando as credenciais do servidor
                  Comercial. Configure as variÃ¡veis de ambiente (API Key e App
                  ID) do projeto gestaopro-761e1 para habilitar o acesso.
                </p>
              </div>
            )}

          <form onSubmit={handleSubmit} className="space-y-4 font-sans">
            {!isLogin && (
              <div>
                <label className="block text-xs font-bold text-slate-300 uppercase tracking-wider mb-1.5">
                  Nome Completo
                </label>
                <input
                  type="text"
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  required
                  className="w-full bg-[#032654] border border-[#0d4182] text-white px-4 py-3.5 rounded-xl focus:ring-2 focus:ring-sky-500 outline-none transition-all placeholder-slate-500 text-sm font-medium"
                  placeholder="Seu nome"
                />
              </div>
            )}
            <div>
              <label className="block text-xs font-bold text-slate-300 uppercase tracking-wider mb-1.5">
                Email
              </label>
              <input
                type="email"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                required
                className="w-full bg-[#032654] border border-[#0d4182] text-white px-4 py-3.5 rounded-xl focus:ring-2 focus:ring-sky-500 outline-none transition-all placeholder-slate-500 text-sm font-medium"
                placeholder="seu@email.com"
              />
            </div>
            <div>
              <label className="block text-xs font-bold text-slate-300 uppercase tracking-wider mb-1.5">
                Senha
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                required
                className="w-full bg-[#032654] border border-[#0d4182] text-white px-4 py-3.5 rounded-xl focus:ring-2 focus:ring-sky-500 outline-none transition-all placeholder-slate-500 text-sm font-medium"
                placeholder="â€¢â€¢â€¢â€¢â€¢â€¢â€¢â€¢"
              />
            </div>

            {isLogin && (
              <div className="flex justify-end">
                <button
                  type="button"
                  onClick={async () => {
                    let resetEmail = email;
                    if (!resetEmail) {
                      const inputEmail = window.prompt(
                        "Por favor, digite seu e-mail para receber o link de redefiniÃ§Ã£o de senha:",
                      );
                      if (!inputEmail) return;
                      resetEmail = inputEmail;
                    }
                    try {
                      await sendPasswordResetEmail(auth, resetEmail);
                      onToast(
                        "E-mail de redefiniÃ§Ã£o enviado com sucesso! Verifique sua caixa de entrada.",
                        "success",
                      );
                    } catch (err: any) {
                      onToast(
                        "Erro ao enviar e-mail. Verifique se o endereÃ§o Ã© vÃ¡lido.",
                        "error",
                      );
                    }
                  }}
                  className="text-xs font-bold text-sky-400 hover:text-sky-300 hover:underline transition-colors cursor-pointer"
                >
                  Esqueci minha senha
                </button>
              </div>
            )}

            <button
              type="submit"
              disabled={loading}
              className="w-full bg-gradient-to-tr from-sky-500 to-blue-600 hover:from-sky-600 hover:to-blue-700 text-white font-bold py-4 rounded-xl shadow-lg transition-all disabled:opacity-50 disabled:cursor-not-allowed active:scale-[0.98] cursor-pointer"
            >
              {loading
                ? "Processando..."
                : isLogin
                  ? "Entrar no Sistema"
                  : "Criar Minha Conta"}
            </button>
          </form>

          <div className="mt-8 text-center pt-2 border-t border-[#092e5c]">
            <button
              onClick={() => setIsLogin(!isLogin)}
              className="text-sm font-semibold text-sky-400 hover:text-sky-300 hover:underline cursor-pointer"
            >
              {isLogin
                ? "NÃ£o tem uma conta? Cadastre-se"
                : "JÃ¡ tem uma conta? FaÃ§a login"}
            </button>
          </div>

          {/* Android App Promotion Card on Login */}
          {!isAppInstalled && (
            <div className="mt-8 pt-6 border-t border-[#092e5c] space-y-4">
              <div className="bg-[#032554]/60 p-5 rounded-2xl border border-sky-500/10 text-white relative overflow-hidden transition-all duration-300">
                <div className="flex items-start space-x-3.5">
                  <div className="p-2.5 bg-sky-950/80 rounded-xl border border-sky-500/20 text-emerald-400 flex items-center justify-center shadow shrink-0">
                    <Smartphone size={24} />
                  </div>
                  <div className="space-y-1">
                    <h4 className="text-sm font-extrabold text-white leading-tight">
                      Instalar Aplicativo (Android)
                    </h4>
                    <p className="text-xs text-slate-300 leading-relaxed font-semibold">
                      Deseja usar no celular? Instale o App para usar{" "}
                      <strong className="text-emerald-400 font-extrabold">
                        com ou sem internet
                      </strong>
                      . Sincroniza automÃ¡tico ao conectar.
                    </p>
                  </div>
                </div>

                <div className="flex items-center space-x-2 mt-4">
                  <button
                    onClick={handleInstallClick}
                    className="flex-1 flex items-center justify-center space-x-1.5 px-3 py-2.5 bg-emerald-500 hover:bg-emerald-600 text-slate-950 font-extrabold text-xs rounded-lg shadow-md hover:scale-[1.01] transition-all cursor-pointer"
                  >
                    <Download size={14} />
                    <span>Instalar no Aparelho</span>
                  </button>
                  <button
                    onClick={() => setShowInstallGuide(!showInstallGuide)}
                    className="px-3 py-2.5 bg-white/10 hover:bg-white/15 text-slate-100 font-bold text-xs rounded-lg transition-all cursor-pointer flex-1"
                  >
                    InstruÃ§Ãµes
                  </button>
                </div>

                {showInstallGuide && (
                  <div className="mt-4 pt-4 border-t border-[#092e5c] space-y-3 text-xs">
                    <div className="space-y-1">
                      <span className="text-[10px] font-black uppercase text-emerald-400">
                        Passo 1:
                      </span>
                      <p className="text-slate-300 font-semibold leading-relaxed">
                        Abra este endereÃ§o no{" "}
                        <strong className="text-white font-bold">
                          Google Chrome
                        </strong>{" "}
                        do seu Android.
                      </p>
                    </div>
                    <div className="space-y-1">
                      <span className="text-[10px] font-black uppercase text-emerald-400">
                        Passo 2:
                      </span>
                      <p className="text-slate-300 font-semibold leading-relaxed">
                        Toque nos{" "}
                        <strong className="text-white font-bold">
                          trÃªs pontinhos (â‹®)
                        </strong>{" "}
                        no canto superior direito.
                      </p>
                    </div>
                    <div className="space-y-1">
                      <span className="text-[10px] font-black uppercase text-emerald-400">
                        Passo 3:
                      </span>
                      <p className="text-slate-300 font-semibold leading-relaxed">
                        Selecione{" "}
                        <strong className="text-emerald-400 font-extrabold">
                          "Instalar aplicativo"
                        </strong>{" "}
                        ou{" "}
                        <strong className="text-emerald-400 font-extrabold">
                          "Adicionar Ã  tela inicial"
                        </strong>
                        .
                      </p>
                    </div>
                  </div>
                )}
              </div>
            </div>
          )}
        </div>

        {/* Humble system credits info */}
        <div className="text-center text-[10px] text-slate-500 font-mono tracking-widest mt-6">
          OESTE HUNTER Â© {new Date().getFullYear()}
        </div>
      </div>

      {/* RIGHT COLUMN: The majestic interactive Oeste Hunter logo artwork or Custom Logo */}
      <div className="hidden md:flex flex-1 items-center justify-center bg-[#01112c] p-12 relative overflow-hidden z-0">
        {/* Subtle grid mesh backdrop */}
        <div className="absolute inset-0 bg-[radial-gradient(#082a5c_1px,transparent_1px)] [background-size:24px_24px] opacity-25" />

        {/* Animated ambient outer halo circles */}
        <div className="absolute w-[600px] h-[600px] border border-[#0d4182]/20 rounded-full animate-pulse" />
        <div className="absolute w-[800px] h-[800px] border border-[#0d4182]/10 rounded-full opacity-60" />

        {/* SVG ART Container */}
        <div className="relative z-10 w-full flex justify-center">
          {botConfig?.loginLogo ? (
            <img
              src={botConfig.loginLogo}
              alt="Logo Promocional"
              className="w-full max-w-[560px] aspect-square rounded-3xl object-contain drop-shadow-[0_35px_60px_rgba(14,116,253,0.35)] border border-slate-700/40 p-12 bg-[#011a3c]/50 animate-fade-in"
              referrerPolicy="no-referrer"
            />
          ) : (
            /* Oeste Hunter Badge SVG */
            <svg
              viewBox="0 0 1000 1000"
              className="w-full max-w-[560px] aspect-square drop-shadow-[0_25px_60px_rgba(14,116,253,0.35)] select-none"
            >
              <defs>
                <linearGradient
                  id="blueRingGrad"
                  x1="0%"
                  y1="0%"
                  x2="100%"
                  y2="100%"
                >
                  <stop offset="0%" stopColor="#0a397a" />
                  <stop offset="50%" stopColor="#125cb5" />
                  <stop offset="100%" stopColor="#082c5f" />
                </linearGradient>
                <linearGradient
                  id="wolfEyeGrad"
                  x1="0%"
                  y1="0%"
                  x2="100%"
                  y2="0%"
                >
                  <stop offset="0%" stopColor="#00f0ff" />
                  <stop offset="100%" stopColor="#00a8ff" />
                </linearGradient>
                <linearGradient
                  id="muzzleGrad"
                  x1="0%"
                  y1="0%"
                  x2="0%"
                  y2="100%"
                >
                  <stop offset="0%" stopColor="#ffffff" />
                  <stop offset="100%" stopColor="#cfd8dc" />
                </linearGradient>
                <linearGradient
                  id="bannerGrad"
                  x1="0%"
                  y1="0%"
                  x2="100%"
                  y2="0%"
                >
                  <stop offset="0%" stopColor="#010f24" />
                  <stop offset="50%" stopColor="#051c3d" />
                  <stop offset="100%" stopColor="#010d21" />
                </linearGradient>
                <filter id="glow" x="-20%" y="-20%" width="140%" height="140%">
                  <feGaussianBlur stdDeviation="8" result="blur" />
                  <feComposite in="SourceGraphic" in2="blur" operator="over" />
                </filter>
                <filter
                  id="eyeGlow"
                  x="-50%"
                  y="-50%"
                  width="200%"
                  height="200%"
                >
                  <feGaussianBlur stdDeviation="6" result="blur" />
                  <feComposite in="SourceGraphic" in2="blur" operator="over" />
                </filter>
              </defs>

              {/* Target Crosshairs Reticle */}
              <g stroke="#ffffff" strokeWidth="2.5" opacity="0.3">
                {/* Vertical Crosshair Line */}
                <line x1="500" y1="20" x2="500" y2="980" />
                {/* Horizontal Crosshair Line */}
                <line x1="20" y1="500" x2="980" y2="500" />

                {/* Target ticks (top, bottom, left, right) */}
                <line x1="500" y1="80" x2="520" y2="80" />
                <line x1="500" y1="140" x2="515" y2="140" />
                <line x1="500" y1="200" x2="520" y2="200" />

                <line x1="500" y1="920" x2="520" y2="920" />
                <line x1="500" y1="860" x2="515" y2="860" />
                <line x1="500" y1="800" x2="520" y2="800" />

                <line x1="80" y1="500" x2="80" y2="520" />
                <line x1="140" y1="500" x2="140" y2="515" />
                <line x1="200" y1="500" x2="200" y2="520" />

                <line x1="920" y1="500" x2="920" y2="520" />
                <line x1="860" y1="500" x2="860" y2="515" />
                <line x1="800" y1="500" x2="800" y2="520" />
              </g>

              {/* Target Reticle Outer Box ticks */}
              <rect
                x="480"
                y="40"
                width="40"
                height="20"
                fill="none"
                stroke="#ffffff"
                strokeWidth="3"
                opacity="0.4"
              />
              <rect
                x="480"
                y="940"
                width="40"
                height="20"
                fill="none"
                stroke="#ffffff"
                strokeWidth="3"
                opacity="0.4"
              />
              <rect
                x="40"
                y="480"
                width="20"
                height="40"
                fill="none"
                stroke="#ffffff"
                strokeWidth="3"
                opacity="0.4"
              />
              <rect
                x="940"
                y="480"
                width="20"
                height="40"
                fill="none"
                stroke="#ffffff"
                strokeWidth="3"
                opacity="0.4"
              />

              {/* 1. Outer target circle with dashes */}
              <circle
                cx="500"
                cy="500"
                r="445"
                fill="none"
                stroke="#ffffff"
                strokeWidth="3"
                strokeDasharray="16 20"
                opacity="0.35"
              />

              {/* 2. Concentric circle borders */}
              <circle
                cx="500"
                cy="500"
                r="415"
                fill="none"
                stroke="#ffffff"
                strokeWidth="2.5"
                opacity="0.4"
              />

              {/* 3. Main Thick Ring Outer Rim */}
              <circle
                cx="500"
                cy="500"
                r="400"
                fill="none"
                stroke="#ffffff"
                strokeWidth="4"
              />

              {/* 4. The Mighty Blue Ring Body */}
              <circle
                cx="500"
                cy="500"
                r="348"
                fill="none"
                stroke="url(#blueRingGrad)"
                strokeWidth="100"
              />

              {/* 5. Inner Rim of the Blue Ring */}
              <circle
                cx="500"
                cy="500"
                r="298"
                fill="none"
                stroke="#ffffff"
                strokeWidth="4"
              />

              {/* 6. Main Inner Graphic Backdrop (Turquoise circle) */}
              <circle
                cx="500"
                cy="500"
                r="294"
                fill="#009be1"
                stroke="#ffffff"
                strokeWidth="2"
              />
              <circle cx="500" cy="500" r="275" fill="#0388c7" />

              {/* Curves for circular text alignment */}
              {/* Path for 'OESTE' arched on top (left-to-right) */}
              <path
                id="topArchPath"
                d="M 160,500 A 340,340 0 0,1 840,500"
                fill="none"
              />

              {/* Path for 'OESTE HUNTER' arched on bottom (right-to-left) */}
              <path
                id="bottomArchPath"
                d="M 840,500 A 340,340 0 0,1 160,500"
                fill="none"
              />

              {/* Arched Texts */}
              <text
                fontFamily="'Inter', sans-serif"
                fontWeight="900"
                fontSize="75"
                fill="#ffffff"
                letterSpacing="18"
              >
                <textPath
                  href="#topArchPath"
                  startOffset="50%"
                  textAnchor="middle"
                >
                  OESTE
                </textPath>
              </text>

              <text
                fontFamily="'Inter', sans-serif"
                fontWeight="900"
                fontSize="44"
                fill="#ffffff"
                letterSpacing="14"
              >
                <textPath
                  href="#bottomArchPath"
                  startOffset="50%"
                  textAnchor="middle"
                >
                  OESTE HUNTER
                </textPath>
              </text>

              {/* ======================================= */}
              {/* WOLF HEAD INTERIOR ELEMENT MASCOT ART   */}
              {/* ======================================= */}
              <g id="wolfMascot" transform="translate(0, -35)">
                {/* Wolf Ears Behind */}
                {/* Left ear dark back */}
                <polygon
                  points="350,330 435,420 380,480"
                  fill="#020f2b"
                  stroke="#ffffff"
                  strokeWidth="3"
                />
                {/* Left ear internal blue */}
                <polygon points="365,345 425,415 385,465" fill="#0096e6" />

                {/* Right ear dark back */}
                <polygon
                  points="650,330 565,420 620,480"
                  fill="#020f2b"
                  stroke="#ffffff"
                  strokeWidth="3"
                />
                {/* Right ear internal blue */}
                <polygon points="635,345 575,415 615,465" fill="#0096e6" />

                {/* Wolf Forehead and Cheek structure */}
                {/* Base Head polygon */}
                <polygon
                  points="500,380 340,500 370,625 500,680 630,625 660,500"
                  fill="#03112b"
                />

                {/* White outer framing highlights (Cheek fur) */}
                {/* Left cheek outer fluff */}
                <polygon
                  points="340,500 310,560 385,585"
                  fill="#ffffff"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />
                <polygon
                  points="310,560 330,630 400,610"
                  fill="#ffffff"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />

                {/* Right cheek outer fluff */}
                <polygon
                  points="660,500 690,560 615,585"
                  fill="#ffffff"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />
                <polygon
                  points="690,560 670,630 600,610"
                  fill="#ffffff"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />

                {/* Intermediate Blue Shadows Cheeks */}
                <polygon points="340,500 385,585 410,515" fill="#0a3c7c" />
                <polygon points="660,500 615,585 590,515" fill="#0a3c7c" />

                {/* Side Dark fur shades */}
                <polygon
                  points="410,515 385,585 440,590 460,530"
                  fill="#00183b"
                />
                <polygon
                  points="590,515 615,585 560,590 540,530"
                  fill="#00183b"
                />

                {/* Center forehead wolf shield (cyan core) */}
                <polygon points="500,380 460,470 500,510" fill="#00bdff" />
                <polygon points="500,380 540,470 500,510" fill="#00bdff" />

                <polygon points="500,395 470,470 500,500" fill="#ffffff" />
                <polygon points="500,395 530,470 500,500" fill="#ffffff" />

                {/* Wolf Eyes Areas (Black framing masks) */}
                <polygon
                  points="420,490 470,510 460,535 410,515"
                  fill="#010614"
                />
                <polygon
                  points="580,490 530,510 540,535 590,515"
                  fill="#010614"
                />

                {/* Fierce Cyan Eyes */}
                <polygon
                  points="432,498 462,510 452,525 430,512"
                  fill="url(#wolfEyeGrad)"
                  filter="url(#eyeGlow)"
                />
                <polygon
                  points="568,498 538,510 548,525 570,512"
                  fill="url(#wolfEyeGrad)"
                  filter="url(#eyeGlow)"
                />

                {/* Wolf Nose Bridge */}
                <polygon
                  points="500,510 460,530 475,590 500,610"
                  fill="#020f26"
                />
                <polygon
                  points="500,510 540,530 525,590 500,610"
                  fill="#020f26"
                />

                <polygon
                  points="500,510 480,530 485,585 500,600"
                  fill="#0080cf"
                />
                <polygon
                  points="500,510 520,530 515,585 500,600"
                  fill="#0080cf"
                />

                {/* Muzzle (White muzzle side facets) */}
                <polygon
                  points="500,610 440,590 445,635 500,665"
                  fill="url(#muzzleGrad)"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />
                <polygon
                  points="500,610 560,590 555,635 500,665"
                  fill="url(#muzzleGrad)"
                  stroke="#ffffff"
                  strokeWidth="2.5"
                />

                {/* Black Nose Tip */}
                <polygon points="500,620 475,605 525,605" fill="#010614" />
                <polygon points="500,620 485,635 515,635" fill="#010614" />
                <polygon
                  points="475,605 525,605 515,635 485,635"
                  fill="#010614"
                />
                {/* Nose shine */}
                <circle cx="500" cy="612" r="3" fill="#ffffff" />
              </g>

              {/* Left and Right Side Banners - NPS and CAPTAÃ‡ÃƒO DE ALUNOS */}
              {/* LEFT BANNER (NPS) */}
              <g id="leftBanner">
                <polygon
                  points="6,505 130,505 110,615 6,615 30,560"
                  fill="#07336e"
                  stroke="#ffffff"
                  strokeWidth="3"
                />
                <polygon
                  points="12,515 120,515 104,605 12,605"
                  fill="#0b4594"
                />

                <text
                  x="63"
                  y="578"
                  textAnchor="middle"
                  fontFamily="'Inter', sans-serif"
                  fontWeight="900"
                  fontSize="46"
                  fill="#ffffff"
                  letterSpacing="1"
                >
                  NPS
                </text>
              </g>

              {/* RIGHT BANNER (CAPTAÃ‡ÃƒO DE ALUNOS) */}
              <g id="rightBanner">
                <polygon
                  points="994,505 870,505 890,615 994,615 970,560"
                  fill="#07336e"
                  stroke="#ffffff"
                  strokeWidth="3"
                />
                <polygon
                  points="988,515 880,515 896,605 988,605"
                  fill="#0b4594"
                />

                <text
                  x="934"
                  y="555"
                  textAnchor="middle"
                  fontFamily="'Inter', sans-serif"
                  fontWeight="900"
                  fontSize="20"
                  fill="#ffffff"
                  letterSpacing="2"
                >
                  CAPTAÃ‡ÃƒO
                </text>
                <text
                  x="934"
                  y="583"
                  textAnchor="middle"
                  fontFamily="'Inter', sans-serif"
                  fontWeight="900"
                  fontSize="18"
                  fill="#ffffff"
                  letterSpacing="1"
                >
                  DE ALUNOS
                </text>
              </g>

              {/* Giant Horizontal Bottom Ribbon - HUNTER */}
              <g id="hunterBanner" transform="translate(0, 10)">
                {/* Banner Ribbon shadow back folds */}
                <polygon points="180,685 240,685 220,625" fill="#01050e" />
                <polygon points="820,685 760,685 780,625" fill="#01050e" />

                {/* Front Main Banner Body */}
                <polygon
                  points="180,625 820,625 790,735 210,735"
                  fill="url(#bannerGrad)"
                  stroke="#ffffff"
                  strokeWidth="6"
                />

                {/* Inner stroke accent */}
                <polygon
                  points="195,635 805,635 780,725 220,725"
                  fill="none"
                  stroke="#2575fc"
                  strokeWidth="3.5"
                  opacity="0.8"
                />

                {/* Bold Athletics display text - HUNTER */}
                <text
                  x="500"
                  y="702"
                  textAnchor="middle"
                  fontFamily="'Impact', 'Arial Black', 'Inter', sans-serif"
                  fontWeight="900"
                  fontSize="105"
                  fill="#ffffff"
                  letterSpacing="5"
                  filter="url(#glow)"
                >
                  HUNTER
                </text>
              </g>
            </svg>
          )}
        </div>
      </div>

      {/* APK Information Modal */}
      {showApkModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/80 backdrop-blur-sm animate-fade-in">
          <div className="bg-white rounded-3xl p-8 max-w-md w-full shadow-2xl relative overflow-hidden">
            {/* Header / Icon */}
            <div className="mx-auto w-16 h-16 bg-blue-100 rounded-full flex items-center justify-center mb-6 shadow-inner">
              <Download size={32} className="text-blue-600" />
            </div>

            <h3 className="text-xl font-black text-slate-800 text-center mb-2">
              Download do Arquivo APK
            </h3>
            <p className="text-sm text-slate-500 text-center font-medium leading-relaxed mb-6">
              O projeto nativo Android foi gerado e configurado usando
              Capacitor.
            </p>

            <div className="space-y-4 bg-slate-50 p-5 rounded-2xl border border-slate-100 mb-6">
              <div className="flex items-start gap-3">
                <div className="bg-emerald-100 text-emerald-600 p-1.5 rounded-lg shrink-0 mt-0.5">
                  <Smartphone size={18} />
                </div>
                <div>
                  <h4 className="text-sm font-bold text-slate-800">
                    1. InstalaÃ§Ã£o Imediata (Via Chrome)
                  </h4>
                  <p className="text-xs text-slate-600 mt-1 font-medium">
                    Recomendado: Feche esta aba e clique em{" "}
                    <strong className="text-emerald-600">
                      "Instalar no Aparelho"
                    </strong>{" "}
                    na tela de login (usando o Google Chrome no seu celular)
                    para instalaÃ§Ã£o automÃ¡tica PWA/WebAPK direta no aparelho.
                  </p>
                </div>
              </div>

              <div className="w-full h-px bg-slate-200"></div>

              <div className="flex items-start gap-3">
                <div className="bg-amber-100 text-amber-600 p-1.5 rounded-lg shrink-0 mt-0.5">
                  <Download size={18} />
                </div>
                <div>
                  <h4 className="text-sm font-bold text-slate-800">
                    2. Desenvolvedores (CompilaÃ§Ã£o Nativa)
                  </h4>
                  <p className="text-xs text-slate-600 mt-1 font-medium">
                    Devido as limitaÃ§Ãµes do ambiente Cloud, o arquivo{" "}
                    <strong className="font-bold">.apk</strong> real precisa ser
                    compilado localmente: Exporte os arquivos do app, abra a
                    pasta{" "}
                    <code className="bg-slate-200 px-1 py-0.5 rounded font-mono text-amber-800">
                      android/
                    </code>{" "}
                    no Android Studio e compile o APK.
                  </p>
                </div>
              </div>
            </div>

            <div className="flex items-center gap-3">
              <button
                onClick={() => setShowApkModal(false)}
                className="flex-1 px-4 py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl font-bold transition-all cursor-pointer"
              >
                Voltar Ã  Tela Inicial
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function DashboardView({
  leads,
  planner,
  links,
  profile,
  onToast,
  campanhas,
  bomDia,
  forecast,
  periodos,
  metaDia,
  metaSM,
  metaCursos,
  qgLigacoes,
  users,
}: {
  leads: Lead[];
  planner: PlannerTask[];
  links: LinkUtil[];
  profile: UserProfile;
  onToast: (m: string, t?: "success" | "error") => void;
  campanhas: Campanha[];
  bomDia: BomDiaCaptacao[];
  forecast: ForecastCaptacao[];
  periodos: PeriodoCaptacao[];
  metaDia: MetaDia[];
  metaSM: MetaSM[];
  metaCursos: MetaCurso[];
  qgLigacoes: QgLigacao[];
  users: UserProfile[];
}) {
  const [isCustomizing, setIsCustomizing] = useState(false);
  const [linksSearchTerm, setLinksSearchTerm] = useState("");
  const [linksFilterLocal, setLinksFilterLocal] = useState("");
  const [deferredPrompt, setDeferredPrompt] = useState<any>(null);
  const [showInstallGuide, setShowInstallGuide] = useState(false);
  const [isAppInstalled, setIsAppInstalled] = useState(false);

  useEffect(() => {
    if (typeof window === "undefined") return;
    const isStandalone =
      window.matchMedia("(display-mode: standalone)").matches ||
      (window.navigator as any).standalone ||
      document.referrer.includes("android-app://");
    setIsAppInstalled(isStandalone);

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e);
    };

    window.addEventListener("beforeinstallprompt", handleBeforeInstallPrompt);
    return () => {
      window.removeEventListener(
        "beforeinstallprompt",
        handleBeforeInstallPrompt,
      );
    };
  }, []);

  const handleInstallClick = () => {
    if (deferredPrompt) {
      deferredPrompt.prompt();
      deferredPrompt.userChoice.then((choiceResult: { outcome: string }) => {
        if (choiceResult.outcome === "accepted") {
          console.log("User accepted the PWA install prompt");
          setIsAppInstalled(true);
        }
        setDeferredPrompt(null);
      });
    } else {
      setShowInstallGuide(true);
    }
  };

  const defaultWidgets = {
    stats: false,
    links: true,
    planner: true,
    campanhas: false,
    bomDia: true,
    forecast: true,
    periodo: true,
    qgLigacoes: true,
    metaSM: true,
    metaCursos: true,
    aniversarios: true,
  };
  const widgets = profile?.dashboardWidgets
    ? { ...defaultWidgets, ...profile.dashboardWidgets }
    : defaultWidgets;

  const currentMonthNum = new Date().getMonth() + 1; // 1-12
  const monthNamesPt = [
    "Janeiro",
    "Fevereiro",
    "MarÃ§o",
    "Abril",
    "Maio",
    "Junho",
    "Julho",
    "Agosto",
    "Setembro",
    "Outubro",
    "Novembro",
    "Dezembro",
  ];
  const currentMonthName = monthNamesPt[currentMonthNum - 1];

  const currentDayNum = new Date().getDate();
  const checkIsToday = (dob: string) => {
    const parts = dob.split("-");
    if (parts.length !== 3) return false;
    return (
      parseInt(parts[2], 10) === currentDayNum &&
      parseInt(parts[1], 10) === currentMonthNum
    );
  };

  const birthdaysThisMonth = (users || [])
    .filter((u) => {
      if (u.blocked) return false;
      if (!u.dataNascimento) return false;
      const dateParts = u.dataNascimento.split("-");
      if (dateParts.length !== 3) return false;
      const birthMonth = parseInt(dateParts[1], 10);
      return birthMonth === currentMonthNum;
    })
    .sort((a, b) => {
      const dayA = parseInt(a.dataNascimento!.split("-")[2], 10);
      const dayB = parseInt(b.dataNascimento!.split("-")[2], 10);
      return dayA - dayB;
    });

  const today = new Date().toISOString().split("T")[0];
  const activePeriod = periodos.find(
    (p) => today >= p.inicioInscricao && today <= p.fimMatFin,
  );

  // Find meta for today, or find the latest meta as a fallback
  const todayEntry = metaDia.find((m) => m.data === today);
  const latestEntry =
    metaDia.length > 0
      ? [...metaDia].sort((a, b) => b.data.localeCompare(a.data))[0]
      : null;
  const activeMeta = todayEntry || latestEntry;

  const days = [
    "Segunda-feira",
    "TerÃ§a-feira",
    "Quarta-feira",
    "Quinta-feira",
    "Sexta-feira",
    "SÃ¡bado",
    "Domingo",
  ];

  const toggleWidget = async (
    key: keyof NonNullable<UserProfile["dashboardWidgets"]>,
  ) => {
    try {
      const newWidgets = { ...widgets, [key]: !widgets[key] };
      await updateDoc(doc(db, COLLECTIONS.USERS, profile.uid), {
        dashboardWidgets: newWidgets,
      });
      onToast("PreferÃªncias salvas!");
    } catch (err: any) {
      onToast("Erro ao salvar preferÃªncias.", "error");
    }
  };

  return (
    <div className="space-y-8">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold text-slate-800">Dashboard</h2>
        <div className="flex items-center space-x-4">
          <button
            onClick={() => setIsCustomizing(true)}
            className="flex items-center space-x-2 px-4 py-2 bg-white border border-slate-200 rounded-xl text-sm font-bold text-slate-600 hover:bg-slate-50 transition-all"
          >
            <Settings size={18} />
            <span>Personalizar</span>
          </button>
        </div>
      </div>

      {/* Android App Promotion Card */}
      {!isAppInstalled && (
        <div
          id="android-app-prompt-card"
          className="bg-gradient-to-r from-slate-900 via-slate-800 to-indigo-950 p-6 rounded-3xl text-white shadow-xl relative overflow-hidden border border-slate-700/60 transition-all duration-300"
        >
          {/* Decorative design bubbles */}
          <div className="absolute -top-16 -right-16 w-32 h-32 bg-emerald-500/10 rounded-full blur-2xl"></div>
          <div className="absolute -bottom-16 -left-16 w-32 h-32 bg-blue-500/10 rounded-full blur-2xl"></div>

          <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 relative z-10">
            <div className="flex items-start space-x-4">
              <div className="p-3.5 bg-slate-800/80 rounded-2xl border border-slate-700/80 flex items-center justify-center shadow-lg transform hover:scale-105 transition-all shrink-0">
                <img
                  src="/icon.svg"
                  alt="GestÃ£o Oeste"
                  className="w-12 h-12 rounded-xl object-contain"
                />
              </div>
              <div className="space-y-1">
                <div className="flex items-center space-x-2">
                  <span className="px-2.5 py-0.5 bg-emerald-500/20 text-emerald-400 text-[10px] font-black uppercase tracking-wider rounded-md border border-emerald-500/30">
                    InstalaÃ§Ã£o Android
                  </span>
                  <span className="text-xs text-slate-400 font-bold uppercase tracking-wider">
                    Suporte Offline Completo
                  </span>
                </div>
                <h3 className="text-xl font-black tracking-tight leading-none text-white">
                  Instalar Aplicativo GestÃ£o Oeste no Android
                </h3>
                <p className="text-sm text-slate-300 max-w-2xl mt-1.5 leading-relaxed font-semibold">
                  Trabalhe de qualquer lugar! FaÃ§a pedidos de insumos e
                  visualize dados{" "}
                  <strong className="text-emerald-400 font-bold">
                    com ou sem internet
                  </strong>
                  . Ao voltar a ter conexÃ£o, o sistema sincroniza
                  automaticamente com o servidor.
                </p>
              </div>
            </div>

            <div className="flex items-center space-x-3 shrink-0 self-end md:self-center">
              <button
                onClick={handleInstallClick}
                className="flex items-center space-x-2 px-5 py-3 bg-emerald-500 hover:bg-emerald-600 active:transform active:scale-95 text-slate-950 font-extrabold text-sm rounded-xl shadow-lg shadow-emerald-500/20 transition-all cursor-pointer"
              >
                <Smartphone size={18} />
                <span>Instalar Aplicativo</span>
              </button>
              <button
                onClick={() => setShowInstallGuide(!showInstallGuide)}
                className="flex items-center space-x-2 px-4 py-3 bg-white/10 hover:bg-white/15 text-slate-100 font-bold text-sm rounded-xl transition-all cursor-pointer"
              >
                <span>InstruÃ§Ãµes</span>
              </button>
            </div>
          </div>

          {/* Expanded Step-by-Step Installation Guide */}
          {showInstallGuide && (
            <div className="mt-6 pt-6 border-t border-slate-700/60 grid grid-cols-1 md:grid-cols-3 gap-4 text-sm animate-fade-in">
              <div className="bg-slate-800/40 p-4 rounded-2xl border border-slate-700/40 space-y-2">
                <span className="w-6 h-6 rounded-full bg-emerald-500/20 text-emerald-400 font-extrabold flex items-center justify-center text-xs">
                  1
                </span>
                <h4 className="font-extrabold text-white flex items-center gap-1.5 text-xs uppercase tracking-wider">
                  <Chrome size={14} className="text-emerald-400" /> No Google
                  Chrome
                </h4>
                <p className="text-slate-300 text-xs leading-relaxed font-semibold">
                  Abra este site no seu aparelho Android utilizando o navegador{" "}
                  <strong className="text-emerald-400 font-bold">
                    Google Chrome
                  </strong>
                  .
                </p>
              </div>

              <div className="bg-slate-800/40 p-4 rounded-2xl border border-slate-700/40 space-y-2">
                <span className="w-6 h-6 rounded-full bg-emerald-500/20 text-emerald-400 font-extrabold flex items-center justify-center text-xs">
                  2
                </span>
                <h4 className="font-extrabold text-white flex items-center gap-1.5 text-xs uppercase tracking-wider">
                  <Smartphone size={14} className="text-emerald-400" /> Menu de
                  OpÃ§Ãµes
                </h4>
                <p className="text-slate-300 text-xs leading-relaxed font-semibold">
                  Toque nos{" "}
                  <strong className="text-white font-bold">
                    trÃªs pontinhos (â‹®)
                  </strong>{" "}
                  localizados no canto superior direito do navegador Chrome.
                </p>
              </div>

              <div className="bg-slate-800/40 p-4 rounded-2xl border border-slate-700/40 space-y-2">
                <span className="w-6 h-6 rounded-full bg-emerald-500/20 text-emerald-400 font-extrabold flex items-center justify-center text-xs">
                  3
                </span>
                <h4 className="font-extrabold text-white flex items-center gap-1.5 text-xs uppercase tracking-wider">
                  <Download size={14} className="text-emerald-400" /> Instalar
                  App
                </h4>
                <p className="text-slate-300 text-xs leading-relaxed font-semibold">
                  Selecione{" "}
                  <strong className="text-emerald-400 font-bold">
                    "Instalar aplicativo"
                  </strong>{" "}
                  ou{" "}
                  <strong className="text-emerald-400 font-bold">
                    "Adicionar Ã  tela de inÃ­cio"
                  </strong>
                  . Um atalho oficial serÃ¡ criado no seu telefone!
                </p>
              </div>

              <div className="col-span-1 md:col-span-3 flex justify-end mt-2 animate-fade-in">
                <button
                  onClick={() => setShowInstallGuide(false)}
                  className="px-3.5 py-1.5 bg-slate-800 hover:bg-slate-700 text-xs text-slate-300 rounded-lg hover:text-white transition-all font-bold cursor-pointer border border-slate-700"
                >
                  Fechar InstruÃ§Ãµes
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {(() => {
        const todayDateObj = new Date(today + "T12:00:00Z");
        const dayOfWeek = todayDateObj.getUTCDay();
        const startOfWeek = new Date(todayDateObj);
        startOfWeek.setUTCDate(todayDateObj.getUTCDate() - dayOfWeek);
        const endOfWeek = new Date(startOfWeek);
        endOfWeek.setUTCDate(startOfWeek.getUTCDate() + 6);
        const startOfWeekStr = startOfWeek.toISOString().split("T")[0];
        const endOfWeekStr = endOfWeek.toISOString().split("T")[0];

        const thisWeekMetas = metaDia.filter(m => m.data >= startOfWeekStr && m.data <= endOfWeekStr);
        if (thisWeekMetas.length === 0) return null;

        const weekTotYTD = thisWeekMetas.reduce((acc, item) => acc + item.ytdPresencial + item.ytdSemipresencial + item.ytdDigital, 0);
        const weekTotReal = thisWeekMetas.reduce((acc, item) => acc + item.realizadoPresencial + item.realizadoSemipresencial + item.realizadoDigital, 0);
        const weekTotAA = thisWeekMetas.reduce((acc, item) => acc + item.aaPresencial + item.aaSemipresencial + item.aaDigital, 0);

        let statusText = "Abaixo da Meta";
        let statusColor = "bg-rose-50 text-rose-600 border-rose-100";
        if (weekTotYTD > 0 && weekTotReal > weekTotYTD) {
          statusText = "Meta Superada!";
          statusColor = "bg-emerald-50 text-emerald-600 border-emerald-100";
        } else if (weekTotYTD > 0 && weekTotReal === weekTotYTD) {
          statusText = "Meta Atingida";
          statusColor = "bg-blue-50 text-blue-600 border-blue-100";
        }

        return (
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100 space-y-4 mb-6">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center">
              <div>
                <div className="flex items-center space-x-2 text-slate-900">
                  <Target size={20} className="text-indigo-600" />
                  <h3 className="text-lg font-bold">
                    Acompanhamento de Meta Semanal
                  </h3>
                </div>
                <p className="text-xs text-slate-400 font-medium mt-1">
                  Semana: <span className="font-bold">{new Date(startOfWeekStr + "T12:00:00Z").toLocaleDateString("pt-BR")}</span> a <span className="font-bold">{new Date(endOfWeekStr + "T12:00:00Z").toLocaleDateString("pt-BR")}</span>
                </p>
              </div>
              <span className={cn("px-3 py-1.5 rounded-full text-xs font-bold border mt-2 sm:mt-0", statusColor)}>
                {statusText}
              </span>
            </div>
            
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 pt-2">
              <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100/50">
                <p className="text-[10px] uppercase font-bold tracking-wider text-slate-500 mb-1">Ano Anterior (Semana)</p>
                <div className="flex items-end gap-2">
                  <span className="text-2xl font-black text-slate-700">{weekTotAA}</span>
                </div>
              </div>
              <div className="bg-blue-50/50 p-4 rounded-2xl border border-blue-100/50">
                <p className="text-[10px] uppercase font-bold tracking-wider text-blue-600 mb-1">Meta (Semana)</p>
                <div className="flex items-end gap-2">
                  <span className="text-2xl font-black text-blue-700">{weekTotYTD}</span>
                </div>
              </div>
              <div className="bg-emerald-50/50 p-4 rounded-2xl border border-emerald-100/50">
                <p className="text-[10px] uppercase font-bold tracking-wider text-emerald-600 mb-1">Realizado (Semana)</p>
                <div className="flex items-end gap-2">
                  <span className="text-2xl font-black text-emerald-700">{weekTotReal}</span>
                </div>
              </div>
              <div className="bg-amber-50/50 p-4 rounded-2xl border border-amber-100/50">
                <p className="text-[10px] uppercase font-bold tracking-wider text-amber-600 mb-1">Atingimento</p>
                <div className="flex items-end gap-2">
                  <span className="text-2xl font-black text-amber-700">
                    {weekTotYTD > 0 ? ((weekTotReal / weekTotYTD) * 100).toFixed(1) : 0}%
                  </span>
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {activeMeta && (
        <div className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100 space-y-4">
          <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center">
            <div>
              <div className="flex items-center space-x-2 text-slate-900">
                <Target size={20} className="text-blue-600" />
                <h3 className="text-lg font-bold">
                  Acompanhamento de Meta DiÃ¡ria
                </h3>
              </div>
              <p className="text-xs text-slate-400 font-medium mt-1">
                Referente ao dia:{" "}
                <span className="font-bold">
                  {new Date(activeMeta.data + "T00:00:00").toLocaleDateString(
                    "pt-BR",
                  )}
                </span>
                {activeMeta.data === today
                  ? " (Hoje)"
                  : " (Ãšltima meta registrada)"}
              </p>
            </div>

            {(() => {
              const totYTD =
                activeMeta.ytdPresencial +
                activeMeta.ytdSemipresencial +
                activeMeta.ytdDigital;
              const totReal =
                activeMeta.realizadoPresencial +
                activeMeta.realizadoSemipresencial +
                activeMeta.realizadoDigital;

              let statusText = "Abaixo da Meta";
              let statusColor = "bg-rose-50 text-rose-600 border-rose-100";
              if (totReal > totYTD) {
                statusText = "Meta Superada!";
                statusColor =
                  "bg-emerald-50 text-emerald-600 border-emerald-100";
              } else if (totReal === totYTD) {
                statusText = "Meta Atingida";
                statusColor = "bg-blue-50 text-blue-600 border-blue-100";
              }

              return (
                <span
                  className={cn(
                    "px-3 py-1.5 rounded-full text-xs font-bold border mt-2 sm:mt-0",
                    statusColor,
                  )}
                >
                  {statusText}
                </span>
              );
            })()}
          </div>

          <div className="grid grid-cols-1 md:grid-cols-4 gap-4 pt-2">
            <div className="bg-slate-50/50 p-4 rounded-2xl border border-slate-100 flex flex-col justify-between">
              <span className="text-[10px] font-bold text-slate-400 uppercase">
                Boletos NecessÃ¡rios (YTD)
              </span>
              <span className="text-2xl font-black text-slate-800 mt-2">
                {activeMeta.ytdPresencial +
                  activeMeta.ytdSemipresencial +
                  activeMeta.ytdDigital}
              </span>
            </div>

            {(() => {
              const totYTD =
                activeMeta.ytdPresencial +
                activeMeta.ytdSemipresencial +
                activeMeta.ytdDigital;
              const totReal =
                activeMeta.realizadoPresencial +
                activeMeta.realizadoSemipresencial +
                activeMeta.realizadoDigital;

              let color = "text-rose-600";
              if (totReal > totYTD) color = "text-emerald-600";
              else if (totReal === totYTD) color = "text-blue-600";

              return (
                <div className="bg-slate-50/50 p-4 rounded-2xl border border-slate-100 flex flex-col justify-between">
                  <span className="text-[10px] font-bold text-slate-400 uppercase">
                    Total Realizado
                  </span>
                  <span className={cn("text-2xl font-black mt-2", color)}>
                    {totReal}
                  </span>
                </div>
              );
            })()}

            <div className="bg-slate-50/50 p-4 rounded-2xl border border-slate-100 flex flex-col justify-between">
              <span className="text-[10px] font-bold text-slate-400 uppercase">
                Ano Anterior (A.A)
              </span>
              <span className="text-2xl font-black text-slate-500 mt-2">
                {activeMeta.aaPresencial +
                  activeMeta.aaSemipresencial +
                  activeMeta.aaDigital}
              </span>
            </div>

            {(() => {
              const totYTD =
                activeMeta.ytdPresencial +
                activeMeta.ytdSemipresencial +
                activeMeta.ytdDigital;
              const totReal =
                activeMeta.realizadoPresencial +
                activeMeta.realizadoSemipresencial +
                activeMeta.realizadoDigital;
              const pct = totYTD > 0 ? (totReal / totYTD) * 100 : 0;

              let pctBg = "bg-rose-50 text-rose-700";
              if (totReal > totYTD) pctBg = "bg-emerald-50 text-emerald-700";
              else if (totReal === totYTD) pctBg = "bg-blue-50 text-blue-700";

              return (
                <div className="bg-slate-50/50 p-4 rounded-2xl border border-slate-100 flex flex-col justify-between">
                  <span className="text-[10px] font-bold text-slate-400 uppercase">
                    Aproveitamento
                  </span>
                  <div className="flex items-baseline space-x-2 mt-2">
                    <span
                      className={cn(
                        "text-xl font-extrabold px-2.5 py-0.5 rounded-lg",
                        pctBg,
                      )}
                    >
                      {pct.toFixed(0)}%
                    </span>
                  </div>
                </div>
              );
            })()}
          </div>

          <div className="grid grid-cols-2 md:grid-cols-4 gap-4 pt-2 border-t border-slate-100">
            {[
              {
                label: "Presencial",
                ytd: activeMeta.ytdPresencial,
                real: activeMeta.realizadoPresencial,
                aa: activeMeta.aaPresencial,
                accent: "border-l-4 border-l-blue-500",
              },
              {
                label: "Semipresencial",
                ytd: activeMeta.ytdSemipresencial,
                real: activeMeta.realizadoSemipresencial,
                aa: activeMeta.aaSemipresencial,
                accent: "border-l-4 border-l-orange-500",
              },
              {
                label: "Digital",
                ytd: activeMeta.ytdDigital,
                real: activeMeta.realizadoDigital,
                aa: activeMeta.aaDigital,
                accent: "border-l-4 border-l-indigo-500",
              },
              {
                label: "Curso TÃ©cnico",
                ytd: activeMeta.ytdTecnico || 0,
                real: activeMeta.realizadoTecnico || 0,
                aa: activeMeta.aaTecnico || 0,
                accent: "border-l-4 border-l-emerald-500",
              },
            ].map((modal, idx) => {
              let color = "text-rose-600";
              if (modal.real > modal.ytd) color = "text-emerald-600";
              else if (modal.real === modal.ytd) color = "text-blue-600";

              return (
                <div
                  key={idx}
                  className={cn(
                    "bg-slate-50/30 p-3 rounded-xl border border-slate-100 flex justify-between items-center",
                    modal.accent,
                  )}
                >
                  <div>
                    <span className="text-xs font-bold text-slate-700">
                      {modal.label}
                    </span>
                    <span className="block text-[10px] text-slate-400">
                      Ano Ant: {modal.aa}
                    </span>
                  </div>
                  <div className="text-right">
                    <span className="text-[10px] font-bold text-slate-400 block uppercase">
                      Meta / Real
                    </span>
                    <span className="text-xs font-semibold text-slate-600">
                      {modal.ytd}
                    </span>
                    <span className="mx-1 text-slate-300">/</span>
                    <span className={cn("text-xs font-bold", color)}>
                      {modal.real}
                    </span>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Aniversariantes do MÃªs Widget */}
      {widgets.aniversarios !== false && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center space-x-2 text-rose-500 mb-6">
            <Cake size={24} />
            <h3 className="text-xl font-bold text-slate-900">
              Aniversariantes do MÃªs ({currentMonthName})
            </h3>
          </div>
          {birthdaysThisMonth.length > 0 ? (
            <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 xl:grid-cols-4 gap-4">
              {birthdaysThisMonth.map((u) => {
                const bday = parseInt(u.dataNascimento!.split("-")[2], 10);
                const isToday = checkIsToday(u.dataNascimento!);
                return (
                  <div
                    key={u.uid}
                    className={cn(
                      "p-4 rounded-2xl border transition-all flex items-center justify-between",
                      isToday
                        ? "bg-rose-50/50 border-rose-200 shadow-sm shadow-rose-50"
                        : "bg-slate-50/50 border-slate-100 hover:border-slate-200",
                    )}
                  >
                    <div className="flex items-center space-x-3 overflow-hidden">
                      <div
                        className={cn(
                          "w-10 h-10 rounded-full flex items-center justify-center font-bold text-sm shrink-0",
                          isToday
                            ? "bg-rose-600 text-white animate-bounce"
                            : "bg-blue-50 text-blue-600",
                        )}
                      >
                        {u.name.charAt(0).toUpperCase()}
                      </div>
                      <div className="overflow-hidden">
                        <h4 className="font-bold text-slate-800 text-sm truncate">
                          {u.name}
                        </h4>
                        <p className="text-[10px] text-slate-400 font-semibold truncate uppercase tracking-wider">
                          {u.role}
                        </p>
                      </div>
                    </div>
                    <div className="text-right shrink-0">
                      {isToday ? (
                        <span className="inline-block px-2 py-1 bg-amber-100 text-amber-800 text-[10px] font-black rounded-lg uppercase tracking-wide animate-pulse">
                          Hoje! ðŸŽ‰
                        </span>
                      ) : (
                        <span className="text-xs font-black text-slate-500">
                          Dia {bday}
                        </span>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          ) : (
            <div className="text-center py-8 bg-slate-50/50 border border-dashed border-slate-200 rounded-2xl">
              <Cake size={32} className="mx-auto text-slate-300 mb-2" />
              <p className="text-sm text-slate-400 font-semibold">
                Nenhum aniversariante registrado neste mÃªs de {currentMonthName}
                .
              </p>
            </div>
          )}
        </section>
      )}

      {/* Meta SM Dashboard Card */}
      {widgets.metaSM && (metaSM && metaSM.length > 0) && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center space-x-2 text-indigo-600 mb-6">
            <Target size={24} />
            <h3 className="text-xl font-bold text-slate-900">
              Acompanhamento de Meta SM
            </h3>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
            {[...metaSM].sort((a,b) => (b.semestre || "").localeCompare(a.semestre || "")).map(m => (
              <React.Fragment key={m.id}>
                <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100 flex flex-col justify-between">
                  <div>
                    <p className="text-xs font-bold text-slate-500 uppercase">Semestre {m.semestre}</p>
                    <p className="text-lg font-black text-slate-900">{m.realizado}</p>
                    <p className="text-xs text-slate-400">Realizado SM</p>
                  </div>
                  <div className="w-full text-right mt-2 pt-2 border-t border-slate-200">
                    <p className="text-[9px] text-slate-400 font-medium uppercase tracking-wider">
                      Atualizado: {m.createdAt?.seconds ? new Date(m.createdAt.seconds * 1000).toLocaleDateString("pt-BR") : m.createdAt ? new Date(m.createdAt).toLocaleDateString("pt-BR") : "-"}
                    </p>
                  </div>
                </div>
                <div className="bg-blue-50/50 p-4 rounded-2xl border border-blue-100/50">
                  <p className="text-xs font-bold text-slate-500 uppercase">GAP Meta Dia</p>
                  <p className="text-lg font-black">{(() => {
                    const gap = m.realizado - (m.metaDia || 0);
                    return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                  })()}</p>
                  <div className="mt-2 w-full bg-blue-100 rounded-full h-1.5">
                    <div className="bg-blue-500 h-1.5 rounded-full" style={{ width: `${Math.min(100, (m.realizado / (m.metaDia || 1)) * 100)}%` }}></div>
                  </div>
                  <div className="flex justify-between items-center mt-1">
                    <p className="text-xs text-blue-400">Meta: {m.metaDia}</p>
                    <p className="text-xs font-bold text-blue-500">{((m.realizado / (m.metaDia || 1)) * 100).toFixed(1)}%</p>
                  </div>
                </div>
                <div className="bg-emerald-50/50 p-4 rounded-2xl border border-emerald-100/50">
                  <p className="text-xs font-bold text-slate-500 uppercase">GAP A.A</p>
                  <p className="text-lg font-black">{(() => {
                    const gap = m.realizado - (m.metaAA || 0);
                    return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                  })()}</p>
                  <div className="mt-2 w-full bg-emerald-100 rounded-full h-1.5">
                    <div className="bg-emerald-500 h-1.5 rounded-full" style={{ width: `${Math.min(100, (m.realizado / (m.metaAA || 1)) * 100)}%` }}></div>
                  </div>
                  <div className="flex justify-between items-center mt-1">
                    <p className="text-xs text-emerald-400">Ano Anterior: {m.metaAA}</p>
                    <p className="text-xs font-bold text-emerald-500">{((m.realizado / (m.metaAA || 1)) * 100).toFixed(1)}%</p>
                  </div>
                </div>
                <div className="bg-purple-50/50 p-4 rounded-2xl border border-purple-100/50">
                  <p className="text-xs font-bold text-slate-500 uppercase">GAP Final</p>
                  <p className="text-lg font-black">{(() => {
                    const gap = m.realizado - (m.metaFinal || 0);
                    return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                  })()}</p>
                  <div className="mt-2 w-full bg-purple-100 rounded-full h-1.5">
                    <div className="bg-purple-500 h-1.5 rounded-full" style={{ width: `${Math.min(100, (m.realizado / (m.metaFinal || 1)) * 100)}%` }}></div>
                  </div>
                  <div className="flex justify-between items-center mt-1">
                    <p className="text-xs text-purple-400">Meta: {m.metaFinal}</p>
                    <p className="text-xs font-bold text-purple-500">{((m.realizado / (m.metaFinal || 1)) * 100).toFixed(1)}%</p>
                  </div>
                </div>
              </React.Fragment>
            ))}
          </div>
        </section>
      )}

      {/* Meta Cursos Dashboard Card */}
      {widgets.metaCursos && (metaCursos && metaCursos.length > 0) && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center space-x-2 text-indigo-600 mb-6">
            <Target size={24} />
            <h3 className="text-xl font-bold text-slate-900">
              Acompanhamento de Meta Cursos
            </h3>
          </div>
          <div className="grid grid-cols-1 xl:grid-cols-2 2xl:grid-cols-3 gap-6">
            {[...metaCursos].sort((a,b) => (b.semestre || "").localeCompare(a.semestre || "") || (a.curso || "").localeCompare(b.curso || "")).map(m => (
              <div key={m.id} className="bg-slate-50 border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
                <div className="bg-indigo-600 p-4 flex justify-between items-center">
                  <h4 className="font-bold text-white text-sm uppercase tracking-wider">{m.curso}</h4>
                  <span className="bg-white/20 text-white text-[10px] font-bold px-2 py-1 rounded-full uppercase">{m.semestre}</span>
                </div>
                <div className="p-4">
                  <table className="w-full text-xs">
                    <thead>
                      <tr className="text-slate-400 font-bold uppercase tracking-tighter">
                        <th className="text-left pb-2">Indicador</th>
                        <th className="text-center pb-2">INSC</th>
                        <th className="text-center pb-2">FINANC</th>
                        <th className="text-center pb-2">ACAD</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {[
                        { label: "Meta Final", key: "metaFinal", color: "text-slate-600" },
                        { label: "Meta Dia", key: "metaDia", color: "text-slate-600" },
                        { label: "Ano Anterior", key: "metaAA", color: "text-slate-400" },
                        { label: "Realizado", key: "realizado", color: "text-emerald-600 font-bold" }
                      ].map((row, idx) => (
                        <tr key={idx} className="hover:bg-white/50 transition-colors">
                          <td className="py-2 font-semibold text-slate-500">{row.label}</td>
                          <td className={`py-2 text-center ${row.color}`}>{m.inscritos?.[row.key as keyof typeof m.inscritos] ?? m[row.key as keyof typeof m] ?? 0}</td>
                          <td className={`py-2 text-center ${row.color}`}>{m.financeiro?.[row.key as keyof typeof m.financeiro] ?? "-"}</td>
                          <td className={`py-2 text-center ${row.color}`}>{m.academico?.[row.key as keyof typeof m.academico] ?? "-"}</td>
                        </tr>
                      ))}
                      
                      {/* Calculated Gaps */}
                      {[
                        { label: "Gap Meta Dia", metaKey: "metaDia" },
                        { label: "Gap Ano Ant.", metaKey: "metaAA" },
                        { label: "Gap Final", metaKey: "metaFinal" }
                      ].map((row, idx) => (
                        <tr key={`calc-${idx}`} className="bg-slate-100/50">
                          <td className="py-1.5 font-bold text-[9px] text-slate-400 uppercase">{row.label}</td>
                          <td className="py-1.5 text-center text-[10px] font-bold">
                            {(() => {
                              const real = m.inscritos?.realizado ?? m.realizado ?? 0;
                              const meta = m.inscritos?.[row.metaKey as keyof typeof m.inscritos] ?? m[row.metaKey as keyof typeof m] ?? 0;
                              const gap = real - meta;
                              if (gap === 0 && !m.inscritos) return <span className="text-slate-600">0</span>;
                              return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                            })()}
                          </td>
                          <td className="py-1.5 text-center text-[10px] font-bold">
                            {(() => {
                              if (!m.financeiro) return <span className="text-slate-400">-</span>;
                              const real = m.financeiro.realizado || 0;
                              const meta = m.financeiro[row.metaKey as keyof typeof m.financeiro] || 0;
                              const gap = real - meta;
                              return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                            })()}
                          </td>
                          <td className="py-1.5 text-center text-[10px] font-bold">
                            {(() => {
                              if (!m.academico) return <span className="text-slate-400">-</span>;
                              const real = m.academico.realizado || 0;
                              const meta = m.academico[row.metaKey as keyof typeof m.academico] || 0;
                              const gap = real - meta;
                              return <span className={gap > 0 ? "text-emerald-600" : gap < 0 ? "text-rose-600" : "text-slate-600"}>{gap > 0 ? "+" : ""}{gap}</span>;
                            })()}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="bg-slate-100 p-2 text-right">
                  <span className="text-[9px] text-slate-400 font-medium uppercase tracking-wider">
                    Atualizado: {m.createdAt?.seconds ? new Date(m.createdAt.seconds * 1000).toLocaleDateString("pt-BR") : m.createdAt ? new Date(m.createdAt).toLocaleDateString("pt-BR") : "-"}
                  </span>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}

      
      {/* Bom Dia CaptaÃ§Ã£o (Complete - All cards) */}
      {widgets.bomDia && bomDia.filter((b) => !b.oculto).length > 0 && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center justify-between mb-6">
            <div className="flex items-center space-x-2 text-emerald-600">
              <Sun size={24} />
              <h3 className="text-xl font-bold text-slate-900">
                Bom Dia CaptaÃ§Ã£o
              </h3>
            </div>
          </div>
          <div className="grid grid-cols-1 xl:grid-cols-2 2xl:grid-cols-3 gap-6">
            {bomDia
              .filter((b) => !b.oculto)
              .map((card) => (
                <div
                  key={card.id}
                  className="bg-slate-50 rounded-2xl border border-slate-100 overflow-hidden"
                >
                  <div className="bg-emerald-600 p-4">
                    <h4 className="font-bold text-white text-sm uppercase tracking-wider">
                      {card.titulo}
                    </h4>
                  </div>
                  <div className="p-4">
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="text-slate-400 font-bold uppercase tracking-tighter">
                          <th className="text-left pb-2">Indicador</th>
                          <th className="text-center pb-2">INSC</th>
                          <th className="text-center pb-2">MAT FIN</th>
                          <th className="text-center pb-2">MAT ACAD</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {[
                          {
                            label: "Meta Final",
                            data: card.metaFinal,
                            color: "text-slate-600",
                          },
                          {
                            label: "Meta Dia",
                            data: card.metaDia,
                            color: "text-slate-600",
                          },
                          {
                            label: "Ano Anterior",
                            data: card.anoAnterior,
                            color: "text-slate-400",
                          },
                          {
                            label: "Real",
                            data: card.real,
                            color: "text-emerald-600 font-bold",
                          },
                        ].map((row, idx) => (
                          <tr
                            key={idx}
                            className="hover:bg-white/50 transition-colors"
                          >
                            <td className="py-2 font-semibold text-slate-500">
                              {row.label}
                            </td>
                            <td className={cn("py-2 text-center", row.color)}>
                              {row.data?.insc ?? 0}
                            </td>
                            <td className={cn("py-2 text-center", row.color)}>
                              {row.data?.matFin ?? 0}
                            </td>
                            <td className={cn("py-2 text-center", row.color)}>
                              {row.data?.matAcad ?? 0}
                            </td>
                          </tr>
                        ))}
                        {/* Calculated Rows */}
                        {[
                          {
                            label: "% Meta Dia",
                            calc: (m: keyof BomDiaMetrics) =>
                              card.metaDia && card.metaDia[m] > 0 && card.real
                                ? `${((card.real[m] / card.metaDia[m]) * 100).toFixed(0)}%`
                                : "0%",
                            color: "text-blue-600 font-bold",
                          },
                          {
                            label: "% Ano Ant.",
                            calc: (m: keyof BomDiaMetrics) =>
                              card.anoAnterior &&
                              card.anoAnterior[m] > 0 &&
                              card.real
                                ? `${((card.real[m] / card.anoAnterior[m]) * 100).toFixed(0)}%`
                                : "0%",
                            color: "text-slate-500 font-bold",
                          },
                          {
                            label: "Gap Meta Dia",
                            calc: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.metaDia) return 0;
                              const val = card.real[m] - card.metaDia[m];
                              return val > 0 ? `+${val}` : val;
                            },
                            color: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.metaDia) return "text-slate-600";
                              const val = card.real[m] - card.metaDia[m];
                              return val > 0 ? "text-emerald-600" : (val < 0 ? "text-rose-600" : "text-slate-600");
                            },
                          },
                          {
                            label: "Gap Ano Ant.",
                            calc: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.anoAnterior) return 0;
                              const val = card.real[m] - card.anoAnterior[m];
                              return val > 0 ? `+${val}` : val;
                            },
                            color: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.anoAnterior) return "text-slate-600";
                              const val = card.real[m] - card.anoAnterior[m];
                              return val > 0 ? "text-emerald-600" : (val < 0 ? "text-rose-600" : "text-slate-600");
                            },
                          },
                          {
                            label: "Gap Meta Final",
                            calc: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.metaFinal) return 0;
                              const val = card.real[m] - card.metaFinal[m];
                              return val > 0 ? `+${val}` : val;
                            },
                            color: (m: keyof BomDiaMetrics) => {
                              if (!card.real || !card.metaFinal) return "text-slate-600";
                              const val = card.real[m] - card.metaFinal[m];
                              return val > 0 ? "text-emerald-600" : (val < 0 ? "text-rose-600" : "text-slate-600");
                            },
                          },
                        ].map((row, idx) => (
                          <tr key={`calc-${idx}`} className="bg-slate-100/50">
                            <td className="py-1.5 font-bold text-[9px] text-slate-400 uppercase">
                              {row.label}
                            </td>
                            <td
                              className={cn(
                                "py-1.5 text-center text-[10px] font-bold",
                                typeof row.color === "function"
                                  ? row.color("insc")
                                  : row.color,
                              )}
                            >
                              {row.calc("insc")}
                            </td>
                            <td
                              className={cn(
                                "py-1.5 text-center text-[10px] font-bold",
                                typeof row.color === "function"
                                  ? row.color("matFin")
                                  : row.color,
                              )}
                            >
                              {row.calc("matFin")}
                            </td>
                            <td
                              className={cn(
                                "py-1.5 text-center text-[10px] font-bold",
                                typeof row.color === "function"
                                  ? row.color("matAcad")
                                  : row.color,
                              )}
                            >
                              {row.calc("matAcad")}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <div className="bg-slate-100 p-2 text-right">
                    <span className="text-[9px] text-slate-400 font-medium uppercase tracking-wider">
                      Atualizado: {card.createdAt?.seconds ? new Date(card.createdAt.seconds * 1000).toLocaleDateString("pt-BR") : card.createdAt ? new Date(card.createdAt).toLocaleDateString("pt-BR") : "-"}
                    </span>
                  </div>
                </div>
              ))}
          </div>
        </section>
      )}

      {/* QG LigaÃ§Ãµes Widget */}
      {widgets.qgLigacoes !== false && qgLigacoes && qgLigacoes.length > 0 && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-xl font-bold text-slate-900 flex items-center">
              <span className="bg-emerald-100 text-emerald-600 p-2 rounded-xl mr-3">
                <Phone size={20} />
              </span>
              QG LigaÃ§Ãµes
            </h3>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
            {qgLigacoes.map((qg) => (
              <div
                key={qg.id}
                className="bg-slate-50 border border-slate-100 rounded-2xl p-4 flex flex-col justify-between items-start"
              >
                <div className="flex items-center space-x-2 text-emerald-600 mb-2 font-bold">
                  <Phone size={16} />
                  <span>{qg.nome}</span>
                </div>
                <div className="text-sm font-semibold text-slate-700">
                  {Array.isArray(qg.diaSemana)
                    ? qg.diaSemana.join(", ")
                    : qg.diaSemana}
                </div>
                <div className="text-xs text-slate-500 font-medium bg-emerald-100/50 px-2 py-1 rounded-md mt-2">
                  {qg.horario}
                </div>
                <div className="w-full text-right mt-2 pt-2 border-t border-slate-200/60">
                  <span className="text-[9px] text-slate-400 font-medium uppercase tracking-wider">
                    Atualizado: {qg.createdAt?.seconds ? new Date(qg.createdAt.seconds * 1000).toLocaleDateString("pt-BR") : qg.createdAt ? new Date(qg.createdAt).toLocaleDateString("pt-BR") : "-"}
                  </span>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}

      {/* Forecasts (Complete - All cards) */}
      {widgets.forecast && forecast.filter((f) => !f.oculto).length > 0 && (
        <section className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-xl font-bold text-slate-900">
              Forecasts de CaptaÃ§Ã£o
            </h3>
            <TrendingUp size={24} className="text-blue-600" />
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-6">
            {[...forecast]
              .filter((f) => !f.oculto)
              .sort((a, b) => a.nome.localeCompare(b.nome))
              .map((f) => {
                const percFech =
                  f.metaFechamento > 0
                    ? ((f.realizado / f.metaFechamento) * 100).toFixed(1)
                    : "0";
                const gapFech = f.realizado - f.metaFechamento;
                const dataFim = new Date(f.dataFim);
                const hoje = new Date();
                const diffTime = dataFim.getTime() - hoje.getTime();
                const diasRestantes = Math.max(
                  1,
                  Math.ceil(diffTime / (1000 * 60 * 60 * 24)),
                );
                const pacing = (Math.abs(gapFech) / diasRestantes).toFixed(1);

                return (
                  <div
                    key={f.id}
                    className="bg-slate-50 p-5 rounded-2xl border border-slate-100"
                  >
                    <div className="flex justify-between items-start mb-4">
                      <div>
                        <h4 className="font-bold text-slate-900">{f.nome}</h4>
                        <p className="text-[10px] text-slate-500 font-medium">
                          AtÃ©{" "}
                          {f.dataFim
                            .split("T")[0]
                            .split("-")
                            .reverse()
                            .join("/")}
                        </p>
                      </div>
                      <span
                        className={`text-[10px] font-bold px-2 py-1 rounded-full ${Number(percFech) >= 100 ? "bg-emerald-100 text-emerald-600" : "bg-blue-100 text-blue-600"}`}
                      >
                        {percFech}%
                      </span>
                    </div>

                    <div className="grid grid-cols-2 gap-4 mb-4">
                      <div>
                        <p className="text-[10px] font-bold text-slate-400 uppercase">
                          Realizado
                        </p>
                        <p className="text-lg font-bold text-emerald-600">
                          {f.realizado || 0}
                        </p>
                      </div>
                      <div>
                        <p className="text-[10px] font-bold text-slate-400 uppercase">
                          Meta
                        </p>
                        <p className="text-lg font-bold text-slate-700">
                          {f.metaFechamento || 0}
                        </p>
                      </div>
                    </div>

                    <div className="space-y-3 pt-4 border-t border-slate-200/60">
                      <div className="flex justify-between items-center">
                        <span className="text-xs font-bold text-slate-500 uppercase tracking-wider pl-1 border-l-2 border-slate-400">
                          Meta Dia YTD
                        </span>
                        <span className="text-xs font-bold text-slate-700">
                          {f.metaDiaYTD || 0}
                        </span>
                      </div>
                      <div className="flex justify-between items-center">
                        <span className="text-xs font-bold text-slate-500 uppercase tracking-wider pl-1 border-l-2 border-rose-400">
                          Gap Fechamento
                        </span>
                        <span
                          className={`text-xs font-bold ${gapFech > 0 ? "text-emerald-600" : gapFech < 0 ? "text-rose-600" : "text-slate-600"}`}
                        >
                          {gapFech > 0 ? "+" : ""}
                          {gapFech}
                        </span>
                      </div>
                      <div className="flex justify-between items-center">
                        <span className="text-xs font-bold text-slate-500 uppercase tracking-wider pl-1 border-l-2 border-blue-400">
                          Pacing (por dia)
                        </span>
                        <span className="text-xs font-bold text-blue-600">
                          {pacing}
                        </span>
                      </div>
                      <div className="flex justify-between items-center bg-slate-200/50 p-2 rounded-lg mt-2">
                        <span className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                          Dias Restantes
                        </span>
                        <span className="text-xs font-bold text-slate-800">
                          {diasRestantes}
                        </span>
                      </div>
                      <div className="w-full text-right mt-2 pt-2 border-t border-slate-200/60">
                        <span className="text-[9px] text-slate-400 font-medium uppercase tracking-wider">
                          Atualizado: {f.createdAt?.seconds ? new Date(f.createdAt.seconds * 1000).toLocaleDateString("pt-BR") : f.createdAt ? new Date(f.createdAt).toLocaleDateString("pt-BR") : "-"}
                        </span>
                      </div>
                    </div>
                  </div>
                );
              })}
          </div>
        </section>
      )}

      {widgets.periodo && periodos.length > 0 && (
        <section>
          <div className="flex items-center justify-between mb-4">
            <h3 className="text-xl font-bold text-slate-900">
              PerÃ­odos da CaptaÃ§Ã£o
            </h3>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
            {periodos.map((p) => {
              const isActive =
                today >= p.inicioInscricao && today <= p.fimMatFin;
              return (
                <div
                  key={p.id}
                  className={cn(
                    "bg-white p-5 rounded-3xl shadow-sm border transition-all",
                    isActive
                      ? "border-blue-500 ring-4 ring-blue-50"
                      : "border-slate-100",
                  )}
                >
                  <div className="flex items-center justify-between mb-4">
                    <div className="flex items-center space-x-3">
                      <div
                        className={cn(
                          "p-2 rounded-xl",
                          isActive
                            ? "bg-blue-600 text-white"
                            : "bg-blue-100 text-blue-600",
                        )}
                      >
                        <Calendar size={20} />
                      </div>
                      <h4 className="font-bold text-slate-900">{p.nome}</h4>
                    </div>
                    {isActive && (
                      <span className="px-2 py-1 bg-emerald-100 text-emerald-600 text-[10px] font-bold rounded-full uppercase">
                        Ativo
                      </span>
                    )}
                  </div>
                  <div className="space-y-4">
                    <div className="flex justify-between items-center p-3 bg-slate-50 rounded-2xl">
                      <div>
                        <p className="text-[10px] font-bold text-slate-400 uppercase">
                          InscriÃ§Ã£o
                        </p>
                        <p className="text-xs font-bold text-slate-700">
                          {formatLocalDateString(p.inicioInscricao)} -{" "}
                          {formatLocalDateString(p.fimInscricao)}
                        </p>
                      </div>
                      <span className="text-xs font-bold text-blue-600">
                        {getWorkingDaysBetween(
                          p.inicioInscricao,
                          p.fimInscricao,
                        )}{" "}
                        dias
                      </span>
                    </div>
                    <div className="flex justify-between items-center p-3 bg-slate-50 rounded-2xl">
                      <div>
                        <p className="text-[10px] font-bold text-slate-400 uppercase">
                          Mat Fin
                        </p>
                        <p className="text-xs font-bold text-slate-700">
                          {formatLocalDateString(p.inicioMatFin)} -{" "}
                          {formatLocalDateString(p.fimMatFin)}
                        </p>
                      </div>
                      <div className="text-right">
                        <span className="text-xs font-bold text-blue-600 block">
                          {getWorkingDaysBetween(p.inicioMatFin, p.fimMatFin)}{" "}
                          dias Ãºteis
                        </span>
                        <span className="text-[10px] font-bold text-slate-500 block">
                          {getWorkingDaysRemaining(p.fimMatFin)} dias restantes
                        </span>
                      </div>
                    </div>
                    <div className="flex justify-between items-center p-3 bg-slate-50 rounded-2xl">
                      <div>
                        <p className="text-[10px] font-bold text-slate-400 uppercase">
                          Mat Acad
                        </p>
                        <p className="text-xs font-bold text-slate-700">
                          {formatLocalDateString(p.inicioMatAcad)} -{" "}
                          {formatLocalDateString(p.fimMatAcad)}
                        </p>
                      </div>
                      <span className="text-xs font-bold text-blue-600">
                        {getWorkingDaysBetween(p.inicioMatAcad, p.fimMatAcad)}{" "}
                        dias
                      </span>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </section>
      )}

      {widgets.links && (
        <section>
          <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between mb-4 gap-4">
            <h3 className="text-xl font-bold text-slate-900">Links Ãšteis</h3>
            <div className="flex items-center gap-2 w-full sm:w-auto">
              <select
                value={linksFilterLocal}
                onChange={(e) => setLinksFilterLocal(e.target.value)}
                className="px-4 py-2 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none text-sm appearance-none"
              >
                <option value="">Todos os Locais</option>
                {Array.from(new Set(links.map(l => l.local).filter(Boolean))).map(local => (
                  <option key={local} value={local}>{local}</option>
                ))}
              </select>
              <div className="relative w-full sm:w-64">
                <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400">
                  <Search size={18} />
                </span>
                <input
                  type="text"
                  placeholder="Buscar links..."
                  value={linksSearchTerm}
                  onChange={(e) => setLinksSearchTerm(e.target.value)}
                  className="w-full pl-10 pr-4 py-2 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none text-sm"
                />
              </div>
            </div>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            {links
              .filter(link => 
                (!linksFilterLocal || link.local === linksFilterLocal) &&
                (!linksSearchTerm || 
                  link.nome.toLowerCase().includes(linksSearchTerm.toLowerCase()) || 
                  link.url.toLowerCase().includes(linksSearchTerm.toLowerCase()) || 
                  (link.local && link.local.toLowerCase().includes(linksSearchTerm.toLowerCase()))
                )
              )
              .map((link) => (
              <a
                key={link.id}
                href={link.url}
                target="_blank"
                rel="noopener noreferrer"
                className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100 flex items-center space-x-3 hover:border-blue-200 hover:bg-blue-50/30 transition-all group"
              >
                <div className="p-2 bg-blue-100 text-blue-600 rounded-lg group-hover:bg-blue-600 group-hover:text-white transition-all shrink-0">
                  <ExternalLink size={18} />
                </div>
                <div className="flex flex-col overflow-hidden">
                  <span className="font-bold text-slate-700 truncate">
                    {link.nome}
                  </span>
                  {link.local && (
                    <span className="text-[10px] text-slate-400 font-medium truncate uppercase tracking-wider">
                      {link.local}
                    </span>
                  )}
                </div>
              </a>
            ))}
            {links.length === 0 && (
              <p className="text-slate-400 text-sm italic">
                Nenhum link cadastrado.
              </p>
            )}
          </div>
        </section>
      )}

      {widgets.planner && (
        <section>
          <h3 className="text-xl font-bold text-slate-900 mb-4">
            Planner da Semana
          </h3>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 xl:grid-cols-7 gap-4">
            {days.map((day) => {
              const tasks = planner.filter((t) => t.dayOfWeek === day);
              return (
                <div
                  key={day}
                  className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden flex flex-col"
                >
                  <div className="bg-slate-50 px-4 py-2 border-b border-slate-100">
                    <span className="text-xs font-bold text-slate-500 uppercase tracking-wider">
                      {day.split("-")[0]}
                    </span>
                  </div>
                  <div className="p-4 flex-1 space-y-2">
                    {tasks.length > 0 ? (
                      tasks.map((task) => (
                        <div
                          key={task.id}
                          className="p-2 bg-blue-50 border-l-4 border-blue-600 rounded-r-lg"
                        >
                          <p className="text-xs font-bold text-blue-900">
                            {task.atendenteName}
                          </p>
                          <p className="text-[10px] text-blue-600 font-medium">
                            {task.baseName}
                          </p>
                        </div>
                      ))
                    ) : (
                      <div className="h-full flex items-center justify-center">
                        <p className="text-xs text-slate-300 italic">Folga</p>
                      </div>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </section>
      )}

      {/* Customization Modal */}
      <AnimatePresence>
        {isCustomizing && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl w-full max-w-md overflow-hidden"
            >
              <div className="p-6 border-b border-slate-100 flex justify-between items-center">
                <h3 className="text-xl font-bold text-slate-900">
                  Personalizar Dashboard
                </h3>
                <button
                  onClick={() => setIsCustomizing(false)}
                  className="text-slate-400 hover:text-slate-600"
                >
                  <X size={24} />
                </button>
              </div>
              <div className="p-6 space-y-4">
                <p className="text-sm text-slate-500 mb-4">
                  Escolha quais blocos vocÃª deseja visualizar na sua tela
                  principal.
                </p>

                {[
                  {
                    id: "periodo",
                    label: "PerÃ­odos da CaptaÃ§Ã£o",
                    icon: Calendar,
                  },
                  { id: "bomDia", label: "Bom Dia CaptaÃ§Ã£o", icon: Sun },
                  { id: "forecast", label: "Forecasts", icon: TrendingUp },
                  { id: "links", label: "Links Ãšteis", icon: ExternalLink },
                  { id: "planner", label: "Planner da Semana", icon: Calendar },
                  { id: "qgLigacoes", label: "QG LigaÃ§Ãµes", icon: Phone },
                  {
                    id: "aniversarios",
                    label: "Aniversariantes do MÃªs",
                    icon: Cake,
                  },
                ].map((item) => (
                  <button
                    key={item.id}
                    onClick={() => toggleWidget(item.id as any)}
                    className={cn(
                      "w-full flex items-center justify-between p-4 rounded-xl border transition-all",
                      widgets[item.id as keyof typeof widgets]
                        ? "bg-blue-50 border-blue-200 text-blue-900"
                        : "bg-white border-slate-100 text-slate-500",
                    )}
                  >
                    <div className="flex items-center space-x-3">
                      <item.icon size={20} />
                      <span className="font-bold">{item.label}</span>
                    </div>
                    <div
                      className={cn(
                        "w-10 h-6 rounded-full relative transition-all",
                        widgets[item.id as keyof typeof widgets]
                          ? "bg-blue-600"
                          : "bg-slate-200",
                      )}
                    >
                      <div
                        className={cn(
                          "absolute top-1 w-4 h-4 bg-white rounded-full transition-all",
                          widgets[item.id as keyof typeof widgets]
                            ? "left-5"
                            : "left-1",
                        )}
                      />
                    </div>
                  </button>
                ))}
              </div>
              <div className="p-6 bg-slate-50 border-t border-slate-100">
                <button
                  onClick={() => setIsCustomizing(false)}
                  className="w-full bg-slate-900 text-white font-bold py-3 rounded-xl hover:bg-slate-800 transition-all"
                >
                  ConcluÃ­do
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

function CadastroView({
  onToast,
  profile,
  calendarioAcoes = [],
  uniqueUnidades = [],
}: {
  onToast: (m: string, t?: "success" | "error") => void;
  profile: UserProfile;
  calendarioAcoes?: CalendarioAcao[];
  uniqueUnidades?: string[];
}) {
  const handleContatoViaSales = async (contact: any, origem: string) => {
    try {
      await addDoc(collection(db, COLLECTIONS.SALES_CONTACTS), {
        contactId: contact.id,
        nome: contact.nome,
        telefone: contact.telefone,
        curso: contact.cursoInteresse || contact.curso || "NÃ£o informado",
        origem,
        createdAt: serverTimestamp(),
      });
      onToast("Contato via Sales registrado com sucesso!", "success");
    } catch (err: any) {
      console.error(err);
      onToast("Erro ao registrar Contato via Sales.", "error");
    }
  };
  
  const [formData, setFormData] = useState({
    acao: "",
    acaoId: "",
    nome: "",
    telefone: "",
    email: "",
    cpf: "",
    cursoInteresse: "",
  });
  const [loading, setLoading] = useState(false);
  const [activeForm, setActiveForm] = useState<"lead" | "promotor">("lead");
  const [promotorData, setPromotorData] = useState({
    nome: "",
    email: "",
    cpf: "",
    dataNascimento: "",
    phone: "",
    chavePix: "",
    unidade: "",
  });

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();

    // Duplicate check
    const cleanCpf = formData.cpf.replace(/\D/g, "");
    const cleanTelefone = formData.telefone.replace(/\D/g, "");

    if (cleanCpf) {
      const qCpf = query(
        collection(db, COLLECTIONS.LEADS),
        where("cpf", "==", cleanCpf),
      );
      const snapCpf = await getDocs(qCpf);
      if (!snapCpf.empty) {
        onToast(
          "AtenÃ§Ã£o: Este CPF jÃ¡ possui um lead cadastrado no sistema.",
          "error",
        );
        return;
      }
    } else if (cleanTelefone) {
      const qTel = query(
        collection(db, COLLECTIONS.LEADS),
        where("telefone", "==", cleanTelefone),
      );
      const snapTel = await getDocs(qTel);
      if (!snapTel.empty) {
        onToast(
          "AtenÃ§Ã£o: Este Telefone jÃ¡ possui um lead cadastrado no sistema.",
          "error",
        );
        return;
      }
    }

    setLoading(true);
    try {
      const newLeadData: any = {
        ...formData,
        cpf: cleanCpf,
        telefone: cleanTelefone,
        converted: false,
        createdAt: serverTimestamp(),
        promotorId: profile.uid,
        promotorName: profile.name,
        promotorRole: profile.role,
        unidade: profile.unidade || "",
        servidor: profile.servidor || "principal",
      };

      if (profile.linkadoA) {
        newLeadData.linkadoA = profile.linkadoA;
      }

      await addDoc(collection(db, COLLECTIONS.LEADS), newLeadData);

      if (newLeadData.acaoId && newLeadData.acaoId !== "manual") {
        try {
          const qLeads = query(
            collection(db, COLLECTIONS.LEADS),
            where("acaoId", "==", newLeadData.acaoId),
          );
          const snapLeads = await getDocs(qLeads);
          await updateDoc(
            doc(db, COLLECTIONS.CALENDARIO_ACOES, newLeadData.acaoId),
            {
              leadsFeitos: snapLeads.size,
            },
          );
        } catch (error) {
          console.error("Error auto-updating action leadsCount:", error);
        }
      }

      onToast("Lead cadastrado com sucesso!");
      setFormData({
        acao: "",
        acaoId: "",
        nome: "",
        telefone: "",
        email: "",
        cpf: "",
        cursoInteresse: "",
      });
    } catch (err: any) {
      onToast(err.message, "error");
    } finally {
      setLoading(false);
    }
  };

  const handlePromotorSubmit = async (e: React.FormEvent) => {
    e.preventDefault();

    const cleanCpf = promotorData.cpf.replace(/\D/g, "");
    const cleanPhone = promotorData.phone.replace(/\D/g, "");
    const cleanEmail = promotorData.email.trim();

    if (!promotorData.nome || !cleanEmail || !cleanPhone) {
      onToast(
        "Por favor, preencha todos os campos obrigatÃ³rios (Nome, Email e Telefone).",
        "error",
      );
      return;
    }

    if (!cleanEmail.includes("@")) {
      onToast("Formato de email invÃ¡lido.", "error");
      return;
    }

    setLoading(true);
    try {
      // 1. Create promoter in Auth with standard base password using secondaryAuth
      const userCredential = await createUserWithEmailAndPassword(
        secondaryAuth,
        cleanEmail,
        "123456",
      );
      await updateProfile(userCredential.user, {
        displayName: `${promotorData.nome}|comercial`,
      });
      const newUid = userCredential.user.uid;

      // 2. Create profile matching promoter/rua rules
      const profileData: any = {
        uid: newUid,
        name: promotorData.nome,
        email: cleanEmail,
        cpf: cleanCpf,
        dataNascimento: promotorData.dataNascimento,
        role: ROLES.PROMOTOR_RUA, // 'Promotor/rua'
        servidor: "comercial", // specified for commercial
        phone: cleanPhone,
        unidade: promotorData.unidade,
        chavePix: promotorData.chavePix,
        blocked: false,
        mustChangePassword: true,
        linkadoA: profile.uid, // linked to the creator FDV
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      };

      // 3. Save profile document
      await setDoc(doc(db, COLLECTIONS.USERS, newUid), profileData);

      // 4. Sign out from secondary auth to avoid trace
      await signOut(secondaryAuth);

      onToast(
        "Promotor/rua cadastrado com sucesso! Senha padrÃ£o: 123456",
        "success",
      );
      setPromotorData({
        nome: "",
        email: "",
        cpf: "",
        dataNascimento: "",
        phone: "",
        chavePix: "",
        unidade: "",
      });
      setActiveForm("lead");
    } catch (err: any) {
      console.error("Auth error details (Promoter Registration):", err);
      let errorMsg = err.message;
      if (
        err.code === "auth/email-already-in-use" ||
        err.message?.includes("email-already-in-use")
      ) {
        errorMsg = "Este email jÃ¡ estÃ¡ em uso.";
      } else if (
        err.code === "auth/weak-password" ||
        err.message?.includes("weak-password")
      ) {
        errorMsg =
          "A senha de cadastro padrÃ£o deve conter pelo menos 6 caracteres.";
      } else if (
        err.code === "auth/invalid-email" ||
        err.message?.includes("invalid-email")
      ) {
        errorMsg = "EndereÃ§o de email invÃ¡lido.";
      }
      onToast(`Erro ao criar promotor: ${errorMsg}`, "error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="max-w-2xl mx-auto">
      <div className="bg-white p-8 rounded-3xl shadow-sm border border-slate-100">
        {profile?.role === ROLES.FDV_COMERCIAL && (
          <div className="flex space-x-2 bg-slate-50 p-1.5 rounded-2xl mb-6 border border-slate-100">
            <button
              type="button"
              onClick={() => setActiveForm("lead")}
              className={`flex-1 py-3 text-xs font-bold rounded-xl transition-all cursor-pointer flex items-center justify-center space-x-2 ${
                activeForm === "lead"
                  ? "bg-gradient-to-r from-sky-500 to-blue-600 text-white shadow shadow-sky-500/20"
                  : "text-slate-400 hover:text-slate-700"
              }`}
            >
              <UserPlus size={16} />
              <span>Cadastrar Novo Lead</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveForm("promotor")}
              className={`flex-1 py-3 text-xs font-bold rounded-xl transition-all cursor-pointer flex items-center justify-center space-x-2 ${
                activeForm === "promotor"
                  ? "bg-gradient-to-r from-sky-500 to-blue-600 text-white shadow shadow-sky-500/20"
                  : "text-slate-400 hover:text-slate-700"
              }`}
            >
              <Users size={16} />
              <span>Cadastrar Promotor de Rua</span>
            </button>
          </div>
        )}

        {activeForm === "lead" ? (
          <>
            <h3 className="text-2xl font-bold text-slate-900 mb-6">
              Cadastrar Novo Lead
            </h3>
            <form onSubmit={handleSubmit} className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="md:col-span-2 space-y-2">
                  <label className="block text-sm font-bold text-slate-700">
                    AÃ§Ã£o / Origem
                  </label>
                  {calendarioAcoes && calendarioAcoes.length > 0 ? (
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <div>
                        <span className="block text-xs font-semibold text-slate-500 mb-1">
                          Selecionar do CalendÃ¡rio
                        </span>
                        <select
                          value={formData.acaoId || ""}
                          onChange={(e) => {
                            const val = e.target.value;
                            if (val === "manual") {
                              setFormData({
                                ...formData,
                                acaoId: "manual",
                                acao: "",
                              });
                            } else {
                              const matched = calendarioAcoes.find(
                                (a) => a.id === val,
                              );
                              setFormData({
                                ...formData,
                                acaoId: val,
                                acao: matched ? matched.nome : "",
                              });
                            }
                          }}
                          className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all text-sm bg-white"
                        >
                          <option value="">Selecione...</option>
                          {calendarioAcoes.map((act) => (
                            <option key={act.id} value={act.id}>
                              {act.nome} ({act.dataInicio})
                            </option>
                          ))}
                          <option value="manual">
                            Outro (Digitar manualmente)
                          </option>
                        </select>
                      </div>
                      {(formData.acaoId === "manual" || !formData.acaoId) && (
                        <div>
                          <span className="block text-xs font-semibold text-slate-500 mb-1">
                            Digitar Nome da AÃ§Ã£o/Origem
                          </span>
                          <input
                            type="text"
                            required={
                              !formData.acaoId || formData.acaoId === "manual"
                            }
                            value={formData.acao}
                            onChange={(e) =>
                              setFormData({ ...formData, acao: e.target.value })
                            }
                            className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all text-sm"
                            placeholder="Ex: Facebook, Panfletagem, etc."
                          />
                        </div>
                      )}
                    </div>
                  ) : (
                    <input
                      type="text"
                      required
                      value={formData.acao}
                      onChange={(e) =>
                        setFormData({ ...formData, acao: e.target.value })
                      }
                      className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      placeholder="Ex: Evento Junino, Facebook, etc."
                    />
                  )}
                </div>
                <div className="md:col-span-2">
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Nome do Candidato
                  </label>
                  <input
                    type="text"
                    required
                    value={formData.nome}
                    onChange={(e) =>
                      setFormData({ ...formData, nome: e.target.value })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="Nome completo"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Telefone (WhatsApp)
                  </label>
                  <input
                    type="tel"
                    required
                    value={formData.telefone}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        telefone: formatPhone(e.target.value),
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="DDD + NÃºmero"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    E-mail (Opcional)
                  </label>
                  <input
                    type="email"
                    value={formData.email}
                    onChange={(e) =>
                      setFormData({ ...formData, email: e.target.value })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="exemplo@gmail.com"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    CPF (Opcional)
                  </label>
                  <input
                    type="text"
                    value={formData.cpf}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        cpf: formatCPF(e.target.value),
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="000.000.000-00"
                  />
                </div>
                <div className="md:col-span-2">
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Curso de Interesse
                  </label>
                  <input
                    type="text"
                    value={formData.cursoInteresse}
                    onChange={(e) =>
                      setFormData({
                        ...formData,
                        cursoInteresse: e.target.value,
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="Ex: AdministraÃ§Ã£o, Direito..."
                  />
                </div>
              </div>
              <button
                type="submit"
                disabled={loading}
                className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-4 rounded-2xl shadow-lg shadow-blue-200 transition-all disabled:opacity-50 flex items-center justify-center space-x-2"
              >
                <Plus size={20} />
                <span>{loading ? "Salvando..." : "Salvar Lead"}</span>
              </button>
            </form>
          </>
        ) : (
          <>
            <h3 className="text-2xl font-bold text-slate-900 mb-2">
              Cadastrar Promotor de Rua
            </h3>
            <p className="text-xs text-slate-500 mb-6 font-medium">
              Os promotores cadastrados por vocÃª ficarÃ£o automaticamente
              vinculados ao seu perfil de FDV e herdarÃ£o todas as regras de
              visualizaÃ§Ã£o do sistema.
            </p>

            <form onSubmit={handlePromotorSubmit} className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="md:col-span-2">
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Nome Completo *
                  </label>
                  <input
                    type="text"
                    required
                    value={promotorData.nome}
                    onChange={(e) =>
                      setPromotorData({ ...promotorData, nome: e.target.value })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="Nome completo do promotor"
                  />
                </div>
                <div className="md:col-span-2">
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Email (Google institucional ou pessoal) *
                  </label>
                  <input
                    type="email"
                    required
                    value={promotorData.email}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        email: e.target.value,
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="exemplo@gmail.com"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Telefone / WhatsApp *
                  </label>
                  <input
                    type="tel"
                    required
                    value={promotorData.phone}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        phone: formatPhone(e.target.value),
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="(00) 00000-0000"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    CPF (Opcional)
                  </label>
                  <input
                    type="text"
                    value={promotorData.cpf}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        cpf: formatCPF(e.target.value),
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="000.000.000-00"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Data de Nascimento (Opcional)
                  </label>
                  <input
                    type="date"
                    value={promotorData.dataNascimento}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        dataNascimento: e.target.value,
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all text-sm"
                  />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Unidade *
                  </label>
                  <select
                    required
                    value={promotorData.unidade}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        unidade: e.target.value,
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all text-sm bg-white"
                  >
                    <option value="">Selecione uma unidade</option>
                    {uniqueUnidades.map((u) => (
                      <option key={u} value={u}>
                        {u}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-1">
                    Chave PIX (Opcional)
                  </label>
                  <input
                    type="text"
                    value={promotorData.chavePix}
                    onChange={(e) =>
                      setPromotorData({
                        ...promotorData,
                        chavePix: e.target.value,
                      })
                    }
                    className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                    placeholder="CPF, E-mail, Telefone ou AleatÃ³ria"
                  />
                </div>
              </div>
              <button
                type="submit"
                disabled={loading}
                className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-4 rounded-2xl shadow-lg shadow-blue-200 transition-all disabled:opacity-50 flex items-center justify-center space-x-2"
              >
                <Plus size={20} />
                <span>
                  {loading ? "Cadastrando..." : "Cadastrar Promotor de Rua"}
                </span>
              </button>
            </form>
          </>
        )}
      </div>
    </div>
  );
}

function HistoricoView({
  leads,
  profile,
  onToast,
  users,
  whatsappMessages,
  botConfig,
  onSendBot,
  onMassSendBot,
  gap,
  basesRenovacao,
  calendarioAcoes = [],
  pedidosCursos = [],
}: {
  leads: Lead[];
  profile: UserProfile;
  onToast: (m: string, t?: "success" | "error") => void;
  users: UserProfile[];
  whatsappMessages: WhatsAppMessage[];
  botConfig: BotConfig;
  onSendBot: (tel: string, msg: string, contactName?: string) => void;
  onMassSendBot: (
    messages: { telefone: string; message: string; nome?: string }[],
  ) => void;
  gap: GapEntry[];
  basesRenovacao: BaseEntry[];
  calendarioAcoes?: CalendarioAcao[];
  pedidosCursos?: PedidoCursoEntry[];
}) {
  const [searchTerm, setSearchTerm] = useState("");
  const [courseFilter, setCourseFilter] = useState("");
  const [baseFilter, setBaseFilter] = useState<string[]>([]);
  const [statusFilter, setStatusFilter] = useState("");
  const [promotorFilter, setPromotorFilter] = useState("");
  const [selectorOpen, setSelectorOpen] = useState(false);
  const [selectedLead, setSelectedLead] = useState<Lead | null>(null);
  const [selectedEntries, setSelectedEntries] = useState<string[]>([]);
  const [massSelectorOpen, setMassSelectorOpen] = useState(false);
  const [isAddMsgModalOpen, setIsAddMsgModalOpen] = useState(false);
  const [newMsgData, setNewMsgData] = useState({ modelName: "", texto: "" });
  const [msgLoading, setMsgLoading] = useState(false);
  const [invalidLeadIds, setInvalidLeadIds] = useState<Set<string>>(new Set());
  const [blockedFilter, setBlockedFilter] = useState<
    "all" | "blocked" | "unblocked"
  >("all");

  const [editModalOpen, setEditModalOpen] = useState(false);
  const [editingLead, setEditingLead] = useState<Lead | null>(null);
  const [historicoSubTab, setHistoricoSubTab] = useState<
    "dashboard" | "lista" | "pedidos_cursos"
  >("dashboard");

  const [editFormData, setEditFormData] = useState({
    nome: "",
    telefone: "",
    email: "",
    cpf: "",
    cursoInteresse: "",
    acao: "",
    acaoId: "",
  });

  const handleVerificacao = () => {
    const invalidIds = new Set<string>();
    leads.forEach((lead) => {
      let match = false;

      if (
        gap.some(
          (g) =>
            (g.cpf &&
              lead.cpf &&
              g.cpf.replace(/\D/g, "") === lead.cpf.replace(/\D/g, "")) ||
            (g.telefone &&
              lead.telefone &&
              g.telefone.replace(/\D/g, "") ===
                lead.telefone.replace(/\D/g, "")) ||
            g.nome.toLowerCase().trim() === lead.nome.toLowerCase().trim(),
        )
      ) {
        match = true;
      }

      if (
        !match &&
        basesRenovacao.some(
          (b) =>
            (b.cpf &&
              lead.cpf &&
              b.cpf.replace(/\D/g, "") === lead.cpf.replace(/\D/g, "")) ||
            (b.telefone &&
              lead.telefone &&
              b.telefone.replace(/\D/g, "") ===
                lead.telefone.replace(/\D/g, "")) ||
            b.nome.toLowerCase().trim() === lead.nome.toLowerCase().trim(),
        )
      ) {
        match = true;
      }

      if (match) {
        invalidIds.add(lead.id);
      }
    });
    setInvalidLeadIds(invalidIds);
    onToast(
      `VerificaÃ§Ã£o concluÃ­da: ${invalidIds.size} leads jÃ¡ estÃ£o cadastrados em GAP/Base LÃ­quida.`,
      "success",
    );
  };

  const uniqueCursos = useMemo(() => {
    return Array.from(
      new Set(leads.map((l) => l.cursoInteresse).filter(Boolean)),
    ).sort();
  }, [leads]);

  const uniqueBases = useMemo(() => {
    return Array.from(new Set(leads.map((l) => l.acao).filter(Boolean))).sort();
  }, [leads]);

  const uniqueStatuses = [
    "Pendente",
    "Sem retorno",
    "Interessado",
    "NÃ£o Interessado",
    "Convertido",
    "Contato via Sales",
  ];

  const uniquePromotores = useMemo(() => {
    return Array.from(
      new Set(leads.map((l) => l.promotorName).filter(Boolean)),
    ).sort();
  }, [leads]);

  const isAdmin = [
    ROLES.ADMIN_MASTER,
    ROLES.LIDER_FDV,
    ROLES.GESTOR_COMERCIAL,
    ROLES.GESTOR_COMERCIAL_COMERCIAL,
    ROLES.QG,
    ROLES.SALA_MATRICULA,
    ROLES.FDV,
    ROLES.PROMOTOR,
    ROLES.PROMOTOR_RUA,
    ROLES.FDV_COMERCIAL,
  ].includes(profile.role);

  const handleAddCustomMessage = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newMsgData.texto.trim()) return;
    setMsgLoading(true);
    try {
      await addDoc(collection(db, COLLECTIONS.WHATSAPP_MESSAGES), {
        tipo: "historico",
        texto: newMsgData.texto,
        nome: newMsgData.modelName || undefined,
        createdAt: serverTimestamp(),
      });
      onToast("Mensagem de histÃ³rico salva!");
      setNewMsgData({ modelName: "", texto: "" });
      setIsAddMsgModalOpen(false);
    } catch (err: any) {
      console.error("Erro ao salvar mensagem:", err);
      onToast(`Erro ao salvar mensagem: ${err.message}`, "error");
    } finally {
      setMsgLoading(false);
    }
  };

  const handleInsertDefaultHistoricoMessages = async () => {
    try {
      const existing = whatsappMessages.filter((m) => m.tipo === "historico");
      if (existing.length > 0) {
        if (
          !window.confirm(
            "JÃ¡ existem mensagens para HistÃ³rico. Deseja adicionar as mensagens padrÃµes mesmo assim?",
          )
        ) {
          return;
        }
      }

      const defaults = [
        "OlÃ¡ [nome], tudo bem? Vimos aqui seu interesse no curso de [curso]. Podemos te ajudar?",
        "Oi [nome], aqui Ã© da faculdade! Recebemos seu cadastro sobre o curso de [curso]. Qual o melhor horÃ¡rio para conversarmos?",
        "OlÃ¡ [nome]! Qual a sua dÃºvida sobre o curso de [curso]?",
      ];

      for (const texto of defaults) {
        await addDoc(collection(db, COLLECTIONS.WHATSAPP_MESSAGES), {
          tipo: "historico",
          texto,
          createdAt: serverTimestamp(),
        });
      }
      onToast("Mensagens padrÃµes de histÃ³rico inseridas!");
    } catch (err: any) {
      onToast("Erro ao inserir mensagens padrÃµes.", "error");
    }
  };

  const filteredLeads = useMemo(() => {
    return leads
      .filter((l) => {
        // Gestor Unidade filtering
        if (profile.role === "Gestor Unidade") {
          if (!profile.unidade || l.unidade !== profile.unidade) {
            return false;
          }
        }

        const matchesSearch =
          !searchTerm ||
          l.nome.toLowerCase().includes(searchTerm.toLowerCase()) ||
          l.telefone.includes(searchTerm) ||
          l.acao.toLowerCase().includes(searchTerm.toLowerCase());
        const matchesCourse =
          !courseFilter || l.cursoInteresse === courseFilter;
        const matchesBase =
          baseFilter.length === 0 || baseFilter.includes(l.acao);
        const matchesStatus = !statusFilter || l.status === statusFilter;
        const matchesPromotor =
          !promotorFilter || l.promotorName === promotorFilter;
        const isBlocked = invalidLeadIds.has(l.id);
        const matchesBlocked =
          blockedFilter === "all" ||
          (blockedFilter === "blocked" && isBlocked) ||
          (blockedFilter === "unblocked" && !isBlocked);
        return (
          matchesSearch &&
          matchesCourse &&
          matchesBase &&
          matchesStatus &&
          matchesPromotor &&
          matchesBlocked
        );
      })
      .sort(
        (a, b) => (b.createdAt?.seconds || 0) - (a.createdAt?.seconds || 0),
      );
  }, [
    leads,
    searchTerm,
    courseFilter,
    baseFilter,
    statusFilter,
    promotorFilter,
    blockedFilter,
    invalidLeadIds,
  ]);

  const stats = useMemo(() => {
    const total = filteredLeads.length;
    const conv = filteredLeads.filter((l) => l.converted).length;
    const userLeads = filteredLeads.filter(
      (l) => l.promotorId === profile.uid,
    ).length;

    // Stats by Course (Top 5)
    const courseGroups: Record<string, number> = {};
    filteredLeads.forEach((l) => {
      const c = l.cursoInteresse || "NÃ£o Informado";
      courseGroups[c] = (courseGroups[c] || 0) + 1;
    });
    const byCourse = Object.entries(courseGroups)
      .map(([name, count]) => ({
        name,
        count,
        percentage: total > 0 ? ((count / total) * 100).toFixed(1) : "0",
      }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 5);

    // Stats by Status
    const statusGroups: Record<string, number> = {
      Pendente: 0,
      Convertido: 0,
      "Sem retorno": 0,
      Interessado: 0,
      "NÃ£o Interessado": 0,
      "Contato via Sales": 0,
    };
    filteredLeads.forEach((l) => {
      const s = l.converted ? "Convertido" : l.status || "Pendente";
      if (statusGroups[s] !== undefined) statusGroups[s] += 1;
      else statusGroups["Pendente"] += 1;
    });
    const byStatus = Object.entries(statusGroups).map(([name, count]) => ({
      name,
      count,
      percentage: total > 0 ? ((count / total) * 100).toFixed(1) : "0",
    }));

    return {
      total,
      conv,
      userLeads,
      rate: total > 0 ? ((conv / total) * 100).toFixed(1) : "0",
      byCourse,
      byStatus,
    };
  }, [filteredLeads, profile]);

  const toggleSelect = (id: string, checked: boolean) => {
    if (checked) {
      setSelectedEntries((prev) => [...prev, id]);
    } else {
      setSelectedEntries((prev) => prev.filter((s) => s !== id));
    }
  };

  const toggleSelectAll = (checked: boolean) => {
    if (checked) {
      setSelectedEntries(
        filteredLeads.filter((l) => !invalidLeadIds.has(l.id)).map((l) => l.id),
      );
    } else {
      setSelectedEntries([]);
    }
  };

  const handleStatusChange = async (id: string, newStatus: string) => {
    try {
      await updateDoc(doc(db, COLLECTIONS.LEADS, id), { status: newStatus });
      onToast("Status atualizado!");
    } catch (err: any) {
      handleFirestoreError(
        err,
        OperationType.UPDATE,
        `${COLLECTIONS.LEADS}/${id}`,
      );
      onToast("Erro ao atualizar status.", "error");
    }
  };

  const handleContatoViaSales = async (contact: any, origem: string) => {
    try {
      await addDoc(collection(db, COLLECTIONS.SALES_CONTACTS), {
        contactId: contact.id,
        nome: contact.nome,
        telefone: contact.telefone,
        curso: contact.cursoInteresse || contact.curso || 'NÃ£o informado',
        origem,
        createdAt: serverTimestamp(),
      });
      onToast("Contato via Sales registrado com sucesso!", "success");
    } catch (err: any) {
      console.error(err);
      onToast("Erro ao registrar Contato via Sales.", "error");
    }
  };

  const handleMoveToGap = async (lead: Lead) => {
    try {
      await addDoc(collection(db, COLLECTIONS.GAP), {
        nome: lead.nome,
        telefone: lead.telefone,
        matAcad: false,
        documentos: {},
        leadId: lead.id,
        createdAt: serverTimestamp(),
      });
      onToast("Candidato movido para o GAP!");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.CREATE, COLLECTIONS.GAP);
      onToast("Erro ao mover para o GAP.", "error");
    }
  };

  const handleDeleteLead = async (id: string) => {
    if (
      !window.confirm("Tem certeza que deseja excluir este lead do histÃ³rico?")
    )
      return;
    try {
      await deleteDoc(doc(db, COLLECTIONS.LEADS, id));
      onToast("Lead excluÃ­do com sucesso!", "success");
      setSelectedEntries((prev) => prev.filter((s) => s !== id));
    } catch (err: any) {
      console.error(err);
      onToast("Erro ao excluir lead.", "error");
    }
  };

  const handleBulkDelete = async () => {
    if (
      !window.confirm(
        `Tem certeza que deseja excluir ${selectedEntries.length} lead(s) do histÃ³rico?`,
      )
    )
      return;
    try {
      const firestoreBatch = writeBatch(db);
      selectedEntries.forEach((id) => {
        firestoreBatch.delete(doc(db, COLLECTIONS.LEADS, id));
      });
      await firestoreBatch.commit();
      onToast(
        `${selectedEntries.length} lead(s) excluÃ­do(s) com sucesso!`,
        "success",
      );
      setSelectedEntries([]);
    } catch (err) {
      console.error(err);
      onToast("Erro ao excluir leads em massa.", "error");
    }
  };

  const handleExport = () => {
    const data = filteredLeads.map((l) => ({
      Nome: l.nome,
      Telefone: l.telefone,
      CPF: l.cpf || "",
      Email: l.email || "",
      Curso: l.cursoInteresse || "",
      Acao: l.acao,
      Promotor: l.promotorName,
      Status: l.converted ? "Convertido" : "Pendente",
      Data: l.createdAt?.seconds
        ? new Date(l.createdAt.seconds * 1000).toLocaleDateString()
        : "",
    }));
    exportToExcel(data, "Historico_Leads");
  };

  const handleExportMalaDireta = () => {
    const data = filteredLeads.map((l) => ({
      Nome: l.nome,
      Email: l.email || "",
    }));
    exportToExcel(data, "Mala_Direta_Leads");
  };

  const handleExportSMS = () => {
    const data = filteredLeads.map((l) => {
      let tel = l.telefone.replace(/\D/g, "");
      if (tel.length > 0 && !tel.startsWith("55")) {
        tel = "55" + tel;
      }
      return { Telefone: tel };
    });
    exportToCSV(data, "SMS_Leads");
  };

  const handleEditClick = (lead: Lead) => {
    setEditingLead(lead);
    setEditFormData({
      nome: lead.nome,
      telefone: lead.telefone,
      email: lead.email || "",
      cpf: lead.cpf || "",
      cursoInteresse: lead.cursoInteresse || "",
      acao: lead.acao,
      acaoId: lead.acaoId || "",
    });
    setEditModalOpen(true);
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingLead) return;
    try {
      const prevAcaoId = editingLead.acaoId;
      const newAcaoId = editFormData.acaoId;

      await updateDoc(doc(db, COLLECTIONS.LEADS, editingLead.id), {
        nome: editFormData.nome,
        telefone: editFormData.telefone,
        cpf: editFormData.cpf,
        cursoInteresse: editFormData.cursoInteresse,
        acao: editFormData.acao,
        acaoId: newAcaoId || "",
      });

      if (prevAcaoId && prevAcaoId !== "manual" && prevAcaoId !== newAcaoId) {
        try {
          const qLeadsOld = query(
            collection(db, COLLECTIONS.LEADS),
            where("acaoId", "==", prevAcaoId),
          );
          const snapOld = await getDocs(qLeadsOld);
          await updateDoc(doc(db, COLLECTIONS.CALENDARIO_ACOES, prevAcaoId), {
            leadsFeitos: snapOld.size,
          });
        } catch (err) {
          console.error(err);
        }
      }

      if (newAcaoId && newAcaoId !== "manual") {
        try {
          const qLeadsNew = query(
            collection(db, COLLECTIONS.LEADS),
            where("acaoId", "==", newAcaoId),
          );
          const snapNew = await getDocs(qLeadsNew);
          await updateDoc(doc(db, COLLECTIONS.CALENDARIO_ACOES, newAcaoId), {
            leadsFeitos: snapNew.size,
          });
        } catch (err) {
          console.error(err);
        }
      }

      onToast("Lead atualizado com sucesso!", "success");
      setEditModalOpen(false);
      setEditingLead(null);
    } catch (err: any) {
      console.error(err);
      onToast("Erro ao editar lead.", "error");
    }
  };

  const handleImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      try {
        const getVal = (row: any, ...keys: string[]) => {
          const rowKeys = Object.keys(row);
          for (const key of keys) {
            const foundKey = rowKeys.find(
              (k) => k.toLowerCase() === key.toLowerCase(),
            );
            if (foundKey && row[foundKey] !== undefined) return row[foundKey];
          }
          return undefined;
        };

        const batch = data.map((item) => {
          const rawStatus = String(getVal(item, "Status", "status") || "")
            .trim()
            .toLowerCase();
          const isConverted =
            rawStatus === "convertido" || getVal(item, "converted") === true;

          return {
            nome: String(getVal(item, "Nome", "nome") || "").trim(),
            telefone: String(
              getVal(item, "Telefone", "telefone") || "",
            ).replace(/\D/g, ""),
            cpf: String(getVal(item, "CPF", "cpf") || "").replace(/\D/g, ""),
            cursoInteresse: String(
              getVal(item, "Curso", "cursoInteresse", "curso") || "",
            ).trim(),
            acao: String(
              getVal(item, "Acao", "acao", "AÃ§Ã£o", "aÃ§Ã£o") || "ImportaÃ§Ã£o",
            ).trim(),
            promotorId: "import",
            promotorName: String(
              getVal(item, "Promotor", "promotorName") || "Sistema",
            ).trim(),
            converted: isConverted,
            unidade: profile.unidade || "",
            createdAt: serverTimestamp(),
          };
        });

        let imported = 0;
        let skipped = 0;
        const insertedCpfs = new Set();
        const insertedTels = new Set();

        for (const entry of batch) {
          const isDupCpf =
            entry.cpf &&
            (leads.some((l) => l.cpf === entry.cpf) ||
              insertedCpfs.has(entry.cpf));
          const isDupTel =
            entry.telefone &&
            (leads.some((l) => l.telefone === entry.telefone) ||
              insertedTels.has(entry.telefone));

          if (!isDupCpf && !isDupTel) {
            await addDoc(collection(db, COLLECTIONS.LEADS), entry);
            if (entry.cpf) insertedCpfs.add(entry.cpf);
            if (entry.telefone) insertedTels.add(entry.telefone);
            imported++;
          } else {
            skipped++;
          }
        }
        onToast(
          `${imported} leads importados! ${skipped > 0 ? `${skipped} ignorados por duplicidade.` : ""}`,
        );
      } catch (err: any) {
        onToast("Erro ao importar leads.", "error");
      }
    });
  };

  return (
    <div className="space-y-6">
      {/* Tab Navigation */}
      <div className="flex items-center gap-1 bg-white p-1 rounded-2xl shadow-sm border border-slate-100 w-fit">
        <button
          onClick={() => setHistoricoSubTab("dashboard")}
          className={cn(
            "flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-bold transition-all",
            historicoSubTab === "dashboard"
              ? "bg-blue-600 text-white shadow-lg shadow-blue-200"
              : "text-slate-500 hover:bg-slate-50",
          )}
        >
          <BarChart3 size={18} />
          <span>Dashboard</span>
        </button>
        <button
          onClick={() => setHistoricoSubTab("lista")}
          className={cn(
            "flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-bold transition-all",
            historicoSubTab === "lista"
              ? "bg-blue-600 text-white shadow-lg shadow-blue-200"
              : "text-slate-500 hover:bg-slate-50",
          )}
        >
          <List size={18} />
          <span>Lista de Leads</span>
        </button>
        <button
          onClick={() => setHistoricoSubTab("pedidos_cursos")}
          className={cn(
            "flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-bold transition-all",
            historicoSubTab === "pedidos_cursos"
              ? "bg-blue-600 text-white shadow-lg shadow-blue-200"
              : "text-slate-500 hover:bg-slate-50",
          )}
        >
          <GraduationCap size={18} />
          <span>Pedidos de Cursos</span>
        </button>
      </div>

      {historicoSubTab === "dashboard" && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <StatCard
              title="Total de Leads"
              value={stats.total}
              icon={Users}
              color="bg-blue-500"
            />
            <StatCard
              title="Convertidos"
              value={stats.conv}
              icon={CheckCircle2}
              color="bg-emerald-500"
            />
            <StatCard
              title="Taxa de Conv."
              value={`${stats.rate}%`}
              icon={TrendingUp}
              color="bg-purple-500"
            />
            <StatCard
              title="Meus Leads"
              value={stats.userLeads}
              icon={UserPlus}
              color="bg-amber-500"
            />
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
              <h3 className="text-base font-bold text-slate-800 mb-4 flex items-center gap-2">
                <Target size={18} className="text-blue-500" />
                Status dos Leads
              </h3>
              <div className="space-y-3">
                {stats.byStatus.map((s) => (
                  <div key={s.name} className="space-y-1">
                    <div className="flex justify-between text-xs font-semibold">
                      <span className="text-slate-600 flex items-center gap-1.5">
                        <span
                          className={cn(
                            "w-2 h-2 rounded-full",
                            s.name === "Convertido" && "bg-emerald-400",
                            s.name === "Pendente" && "bg-amber-400",
                            s.name === "Interessado" && "bg-blue-400",
                            s.name === "NÃ£o Interessado" && "bg-rose-400",
                            s.name === "Sem retorno" && "bg-slate-400",
                            s.name === "Contato via Sales" && "bg-purple-400",
                          )}
                        />
                        {s.name}
                      </span>
                      <span className="text-slate-800 font-bold">
                        {s.count}{" "}
                        <span className="text-slate-400 font-normal">
                          ({s.percentage}%)
                        </span>
                      </span>
                    </div>
                    <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                      <div
                        className={cn(
                          "h-full rounded-full transition-all",
                          s.name === "Convertido" && "bg-emerald-400",
                          s.name === "Pendente" && "bg-amber-400",
                          s.name === "Interessado" && "bg-blue-400",
                          s.name === "NÃ£o Interessado" && "bg-rose-400",
                          s.name === "Sem retorno" && "bg-slate-400",
                            s.name === "Contato via Sales" && "bg-purple-400",
                        )}
                        style={{ width: `${s.percentage}%` }}
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
              <h3 className="text-base font-bold text-slate-800 mb-4 flex items-center gap-2">
                <GraduationCap size={18} className="text-blue-500" />
                Cursos de Interesse (Top 5)
              </h3>
              <div className="space-y-3">
                {stats.byCourse.map((p) => (
                  <div key={p.name} className="space-y-1">
                    <div className="flex justify-between text-xs font-semibold">
                      <span className="text-slate-600 truncate max-w-[200px]">
                        {p.name}
                      </span>
                      <span className="text-slate-800 font-bold">
                        {p.count}{" "}
                        <span className="text-slate-400 font-normal">
                          ({p.percentage}%)
                        </span>
                      </span>
                    </div>
                    <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                      <div
                        className="h-full bg-blue-500 rounded-full transition-all"
                        style={{ width: `${p.percentage}%` }}
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}

      {historicoSubTab === "lista" && (
        <>
          <div className="flex justify-between items-center">
            <h2 className="text-2xl font-bold text-slate-800">
              HistÃ³rico de Leads
            </h2>
            <div className="flex space-x-2">
              {[ROLES.ADMIN_MASTER, ROLES.LIDER_FDV].includes(profile.role) && (
                <button
                  onClick={handleVerificacao}
                  className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold"
                  title="Verificar se leads existem no GAP ou Base LÃ­quida"
                >
                  <Search size={18} />
                  <span>VerificaÃ§Ã£o</span>
                </button>
              )}
              <button
                onClick={() => setIsAddMsgModalOpen(true)}
                className="bg-emerald-50 text-emerald-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-emerald-100 transition-all text-sm font-bold"
              >
                <Plus size={18} />
                <span>Inserir Mensagens</span>
              </button>
              <button
                onClick={handleInsertDefaultHistoricoMessages}
                className="bg-slate-50 text-slate-400 px-3 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-100 transition-all text-[10px] font-bold"
                title="Inserir Mensagens PadrÃµes"
              >
                <MessageSquare size={14} />
              </button>
              <label className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold cursor-pointer">
                <Upload size={18} />
                <span>Importar</span>
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  onChange={handleImport}
                  className="hidden"
                />
              </label>
              <button
                onClick={handleExport}
                className="bg-slate-100 text-slate-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-200 transition-all text-sm font-bold"
              >
                <Download size={18} />
                <span>Exportar Excel</span>
              </button>
              <button
                onClick={handleExportMalaDireta}
                className="bg-emerald-50 text-emerald-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-emerald-100 transition-all text-sm font-bold shadow-sm"
              >
                <Mail size={18} />
                <span>Mala Direta</span>
              </button>
              <button
                onClick={handleExportSMS}
                className="bg-orange-50 text-orange-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-orange-100 transition-all text-sm font-bold shadow-sm"
              >
                <MessageSquare size={18} />
                <span>SMS (CSV)</span>
              </button>
            </div>
          </div>

          <div className="bg-white rounded-3xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="p-6 border-b border-slate-100 flex flex-col xl:flex-row xl:items-center justify-between gap-4">
              <h3 className="text-xl font-bold text-slate-900 whitespace-nowrap font-sans tracking-tight">
                Lista de Leads
              </h3>
              <div className="flex flex-wrap items-center gap-2 w-full xl:w-auto xl:justify-end">
                <div className="relative flex-1 min-w-[200px] xl:flex-none">
                  <Search
                    className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"
                    size={16}
                  />
                  <input
                    type="text"
                    placeholder="Buscar por nome, telefone..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-500 outline-none transition-all text-xs"
                  />
                </div>
                <MultiSelect
                  options={uniqueBases}
                  selectedValues={baseFilter}
                  onChange={setBaseFilter}
                  placeholder="Todas as Origens / AÃ§Ãµes"
                  allLabel="Todas as Origens"
                />
                <select
                  className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500 max-w-[150px] lg:max-w-[200px] truncate"
                  value={courseFilter}
                  onChange={(e) => setCourseFilter(e.target.value)}
                >
                  <option value="">Todos os Cursos</option>
                  {uniqueCursos.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
                <select
                  className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value)}
                >
                  <option value="">Todos os Status</option>
                  {uniqueStatuses.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
                <select
                  className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                  value={blockedFilter}
                  onChange={(e) => setBlockedFilter(e.target.value as any)}
                >
                  <option value="all">VerificaÃ§Ã£o: Todos</option>
                  <option value="blocked">VerificaÃ§Ã£o: Bloqueados</option>
                  <option value="unblocked">VerificaÃ§Ã£o: Ativos</option>
                </select>
                {isAdmin && (
                  <select
                    className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500 max-w-[150px] lg:max-w-[200px] truncate"
                    value={promotorFilter}
                    onChange={(e) => setPromotorFilter(e.target.value)}
                  >
                    <option value="">Todos os Promotores</option>
                    {uniquePromotores.map((p) => (
                      <option key={p} value={p}>
                        {p}
                      </option>
                    ))}
                  </select>
                )}
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left">
                <thead>
                  <tr className="bg-slate-50 text-slate-500 text-xs font-bold uppercase tracking-wider">
                    <th className="px-6 py-4 w-12">
                      <input
                        type="checkbox"
                        checked={
                          filteredLeads.filter((l) => !invalidLeadIds.has(l.id))
                            .length > 0 &&
                          selectedEntries.length ===
                            filteredLeads.filter(
                              (l) => !invalidLeadIds.has(l.id),
                            ).length
                        }
                        onChange={(e) => toggleSelectAll(e.target.checked)}
                      />
                    </th>
                    <th className="px-3 py-4 w-12 text-slate-400">#</th>
                    <th className="px-6 py-4">Candidato</th>
                    <th className="px-6 py-4">AÃ§Ã£o / Origem</th>
                    <th className="px-6 py-4">Promotor</th>
                    <th className="px-6 py-4">Status</th>
                    <th className="px-6 py-4 flex flex-col gap-2">
                      {selectedEntries.length > 0 && botConfig.url && (
                        <button
                          onClick={() => setMassSelectorOpen(true)}
                          className="text-blue-600 font-bold hover:underline py-1 px-2 bg-blue-50 rounded-lg flex items-center gap-1"
                        >
                          <Bot size={14} /> Em Massa
                        </button>
                      )}
                      {selectedEntries.length > 0 && (
                        <button
                          onClick={handleBulkDelete}
                          className="text-rose-600 font-bold hover:underline py-1 px-2 bg-rose-50 rounded-lg flex items-center gap-1"
                        >
                          <Trash2 size={14} /> Excluir ({selectedEntries.length}
                          )
                        </button>
                      )}
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredLeads.map((lead, index) => (
                    <tr
                      key={lead.id}
                      className={cn(
                        "hover:bg-slate-50/50 transition-all",
                        invalidLeadIds.has(lead.id) && "bg-rose-50/50",
                      )}
                    >
                      <td className="px-6 py-4">
                        <input
                          type="checkbox"
                          disabled={invalidLeadIds.has(lead.id)}
                          checked={selectedEntries.includes(lead.id)}
                          onChange={(e) =>
                            !invalidLeadIds.has(lead.id) &&
                            toggleSelect(lead.id, e.target.checked)
                          }
                        />
                      </td>
                      <td className="px-3 py-4 text-xs font-bold text-slate-400 font-mono">
                        {index + 1}
                      </td>
                      <td className="px-6 py-4">
                        <div className="flex flex-col">
                          <span className="font-bold text-slate-900">
                            {lead.nome}
                          </span>
                          <span className="text-xs text-slate-500">
                            {formatPhone(lead.telefone)}
                          </span>
                          {lead.cursoInteresse && (
                            <span className="text-xs text-slate-600 font-medium">
                              Curso: {lead.cursoInteresse}
                            </span>
                          )}
                          {lead.empresa && (
                            <span className="text-[11px] text-indigo-600 font-bold mt-0.5 bg-indigo-50/60 border border-indigo-100/40 px-2 py-0.5 rounded-md self-start">
                              Empresa: {lead.empresa}
                            </span>
                          )}
                          {lead.cpf && (
                            <span className="text-xs text-slate-400">
                              CPF: {formatCPF(lead.cpf)}
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="px-6 py-4 text-sm text-slate-600">
                        {lead.acao}
                      </td>
                      <td className="px-6 py-4 text-sm text-slate-600 font-medium">
                        {lead.promotorName}
                      </td>
                      <td className="px-6 py-4">
                        <select
                          value={lead.status || "Pendente"}
                          onChange={(e) =>
                            handleStatusChange(lead.id, e.target.value)
                          }
                          className={cn(
                            "px-3 py-1 rounded-full text-[10px] font-bold uppercase transition-all border-none focus:ring-0",
                            lead.status === "Convertido"
                              ? "bg-emerald-100 text-emerald-600"
                              : lead.status === "Interessado"
                                ? "bg-blue-100 text-blue-600"
                                : lead.status === "NÃ£o Interessado"
                                  ? "bg-rose-100 text-rose-600"
                                  : lead.status === "Sem retorno"
                                    ? "bg-slate-100 text-slate-600"
                                    : lead.status === "Contato via Sales" ? "bg-purple-100 text-purple-600"
                                    : "bg-amber-100 text-amber-600",
                          )}
                        >
                          <option value="Pendente">Pendente</option>
                          <option value="Sem retorno">Sem retorno</option>
<option value="Contato via Sales">Contato via Sales</option>
                          <option value="Interessado">Interessado</option>
                          <option value="NÃ£o Interessado">
                            NÃ£o Interessado
                          </option>
                          <option value="Convertido">Convertido</option>
                        </select>
                      </td>
                      <td className="px-6 py-4">
                        <div className="flex items-center space-x-3">
                          {!invalidLeadIds.has(lead.id) && (
                            <button
                              onClick={() => {
                                setSelectedLead(lead);
                                setSelectorOpen(true);
                              }}
                              className="inline-flex items-center space-x-1 text-emerald-600 font-bold text-sm hover:text-emerald-700"
                            >
                              <MessageSquare size={14} />
                              <span>WhatsApp</span>
                            </button>
                          )}
                          <button
                            onClick={() => handleContatoViaSales(lead, 'Leads')}
                            className="inline-flex items-center space-x-1 text-sky-600 font-bold text-sm hover:text-sky-700 bg-sky-50 px-2 py-1 rounded-lg"
                            title="Registrar Contato via Sales"
                          >
                            <PhoneOutgoing size={14} />
                            <span>Sales</span>
                          </button>
                          {lead.status === "Convertido" && !invalidLeadIds.has(lead.id) && (
                            <button
                              onClick={() => handleMoveToGap(lead)}
                              className="text-purple-600 hover:text-purple-700 font-bold text-sm flex items-center space-x-1"
                              title="Mover para GAP AcadÃªmico"
                            >
                              <GraduationCap size={14} />
                            </button>
                          )}
                          <button
                            onClick={() => handleEditClick(lead)}
                            className="text-slate-400 hover:text-blue-600 transition-colors"
                            title="Editar Lead"
                          >
                            <Edit2 size={16} />
                          </button>
                          <button
                            onClick={() => handleDeleteLead(lead.id)}
                            className="text-slate-400 hover:text-rose-600 transition-colors"
                            title="Excluir Lead"
                          >
                            <Trash2 size={16} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                  {filteredLeads.length === 0 && (
                    <tr>
                      <td
                        colSpan={7}
                        className="px-6 py-12 text-center text-slate-400 italic"
                      >
                        Nenhum lead encontrado.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}

      {historicoSubTab === "pedidos_cursos" && (
        <div className="space-y-6">
          <div className="flex justify-between items-center bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
            <div>
              <h2 className="text-2xl font-bold text-slate-800">
                Pedidos de Cursos
              </h2>
              <p className="text-slate-500 text-sm mt-1">
                Gere o link e acompanhe os cursos solicitados.
              </p>
            </div>
            <button
              onClick={() => {
                const url = `${window.location.origin}${window.location.pathname}?view=pedido-curso`;
                navigator.clipboard.writeText(url);
                onToast(
                  "Link copiado para a Ã¡rea de transferÃªncia!",
                  "success",
                );
              }}
              className="bg-indigo-600 text-white px-6 py-2.5 rounded-xl font-bold hover:bg-indigo-700 transition-colors shadow-lg shadow-indigo-200 flex items-center space-x-2"
            >
              <Copy size={18} />
              <span>Gerar Link do FormulÃ¡rio</span>
            </button>
          </div>

          <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider">
                    <th className="p-4 font-bold border-b border-slate-100">
                      Nome
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100">
                      Telefone
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100">
                      Curso
                    </th>
                    <th className="p-4 font-bold border-b border-slate-100">
                      Data
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm divide-y divide-slate-50">
                  {pedidosCursos.length === 0 ? (
                    <tr>
                      <td
                        colSpan={4}
                        className="p-8 text-center text-slate-400"
                      >
                        Nenhum pedido registrado.
                      </td>
                    </tr>
                  ) : (
                    pedidosCursos.map((pedido) => (
                      <tr
                        key={pedido.id}
                        className="hover:bg-slate-50/50 transition-colors"
                      >
                        <td className="p-4 font-medium text-slate-700">
                          {pedido.nome}
                        </td>
                        <td className="p-4 text-slate-600">
                          {pedido.telefone}
                        </td>
                        <td className="p-4 text-slate-800 font-semibold">
                          {pedido.curso}
                        </td>
                        <td className="p-4 text-slate-500">
                          {pedido.createdAt
                            ? new Date(
                                pedido.createdAt.toDate(),
                              ).toLocaleDateString()
                            : "-"}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      <WhatsAppMessageSelector
        isOpen={selectorOpen}
        onClose={() => setSelectorOpen(false)}
        leadName={selectedLead?.nome || ""}
        leadCurso={selectedLead?.cursoInteresse || ""}
        messages={whatsappMessages.filter((m) => m.tipo === "historico")}
        onSelect={(msg) => {
          if (selectedLead) {
            window.open(getWhatsAppUrl(selectedLead.telefone, msg), "_blank");
          }
        }}
        botConfig={botConfig}
        onSendBot={(msg, contactName) => {
          if (selectedLead) {
            onSendBot(
              selectedLead.telefone,
              Array.isArray(msg) ? msg[0] : msg,
              contactName || selectedLead.nome,
            );
          }
        }}
      />

      <WhatsAppMessageSelector
        isOpen={massSelectorOpen}
        onClose={() => setMassSelectorOpen(false)}
        leadName="Candidatos"
        messages={whatsappMessages.filter((m) => m.tipo === "historico")}
        onSelect={(msg) => {
          // not used for mass send
        }}
        botConfig={botConfig}
        onSendBot={(msgTemplates) => {
          const templates = Array.isArray(msgTemplates) ? msgTemplates : [msgTemplates];
          const selectedLeadObjs = leads.filter(
            (l) => selectedEntries.includes(l.id) && !invalidLeadIds.has(l.id),
          );
          const messagesPayload = selectedLeadObjs.map((l, idx) => {
            const template = templates[idx % templates.length];
            return {
              telefone: l.telefone,
              message: replaceMessageVariables(template, l),
            };
          });
          onMassSendBot(messagesPayload);
          setMassSelectorOpen(false);
          setSelectedEntries([]);
        }}
        forceBotOnly={true}
      />

      <MessageTemplateModal
        isOpen={isAddMsgModalOpen}
        onClose={() => setIsAddMsgModalOpen(false)}
        tipo="historico"
        onToast={onToast}
        availableVariables={[
          { key: "[nome]", label: "Nome do Lead", previewValue: "JoÃ£o Silva" },
          {
            key: "[curso]",
            label: "Curso",
            previewValue: "Engenharia de Software",
          },
          {
            key: "[unidade]",
            label: "Unidade",
            previewValue: "Unidade Central",
          },
          {
            key: "[data_contato]",
            label: "Data",
            previewValue: new Date().toLocaleDateString("pt-BR"),
          },
          { key: "[saudacao]", label: "SaudaÃ§Ã£o", previewValue: "Bom dia" },
        ]}
      />

      {editModalOpen && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center p-4 bg-black/60 backdrop-blur-sm">
          <motion.div
            initial={{ opacity: 0, scale: 0.95 }}
            animate={{ opacity: 1, scale: 1 }}
            exit={{ opacity: 0, scale: 0.95 }}
            className="bg-white rounded-3xl shadow-2xl w-full max-w-lg overflow-hidden"
          >
            <div className="p-6 border-b border-slate-100 flex justify-between items-center bg-slate-50">
              <h3 className="text-xl font-bold text-slate-900">Editar Lead</h3>
              <button
                onClick={() => {
                  setEditModalOpen(false);
                  setEditingLead(null);
                }}
                className="text-slate-400 hover:text-slate-600"
              >
                <X size={24} />
              </button>
            </div>
            <form onSubmit={handleSaveEdit} className="p-6 space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Nome
                  </label>
                  <input
                    required
                    value={editFormData.nome}
                    onChange={(e) =>
                      setEditFormData({ ...editFormData, nome: e.target.value })
                    }
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Telefone
                  </label>
                  <input
                    required
                    value={editFormData.telefone}
                    onChange={(e) => {
                      e.target.value = formatPhone(e.target.value);
                      setEditFormData({
                        ...editFormData,
                        telefone: e.target.value,
                      });
                    }}
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    E-mail (Opcional)
                  </label>
                  <input
                    type="email"
                    value={editFormData.email}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        email: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                    placeholder="exemplo@gmail.com"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    CPF
                  </label>
                  <input
                    value={editFormData.cpf}
                    onChange={(e) => {
                      e.target.value = formatCPF(e.target.value);
                      setEditFormData({ ...editFormData, cpf: e.target.value });
                    }}
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Curso
                  </label>
                  <input
                    value={editFormData.cursoInteresse}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        cursoInteresse: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                  />
                </div>
                <div className="col-span-2 space-y-2">
                  <label className="block text-xs font-bold text-slate-500">
                    Origem / AÃ§Ã£o
                  </label>
                  {calendarioAcoes && calendarioAcoes.length > 0 ? (
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <div>
                        <span className="block text-[10px] font-semibold text-slate-400 mb-1">
                          Selecionar do CalendÃ¡rio
                        </span>
                        <select
                          value={editFormData.acaoId || ""}
                          onChange={(e) => {
                            const val = e.target.value;
                            if (val === "manual") {
                              setEditFormData({
                                ...editFormData,
                                acaoId: "manual",
                                acao: "",
                              });
                            } else {
                              const matched = calendarioAcoes.find(
                                (a) => a.id === val,
                              );
                              setEditFormData({
                                ...editFormData,
                                acaoId: val,
                                acao: matched ? matched.nome : "",
                              });
                            }
                          }}
                          className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none text-sm bg-white"
                        >
                          <option value="">Selecione...</option>
                          {calendarioAcoes.map((act) => (
                            <option key={act.id} value={act.id}>
                              {act.nome} ({act.dataInicio})
                            </option>
                          ))}
                          <option value="manual">
                            Outro (Digitar manualmente)
                          </option>
                        </select>
                      </div>
                      {(editFormData.acaoId === "manual" ||
                        !editFormData.acaoId) && (
                        <div>
                          <span className="block text-[10px] font-semibold text-slate-400 mb-1">
                            Digitar Nome da AÃ§Ã£o/Origem
                          </span>
                          <input
                            type="text"
                            required={
                              !editFormData.acaoId ||
                              editFormData.acaoId === "manual"
                            }
                            value={editFormData.acao}
                            onChange={(e) =>
                              setEditFormData({
                                ...editFormData,
                                acao: e.target.value,
                              })
                            }
                            className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none text-sm"
                            placeholder="Ex: Facebook, Panfletagem, etc."
                          />
                        </div>
                      )}
                    </div>
                  ) : (
                    <input
                      value={editFormData.acao}
                      onChange={(e) =>
                        setEditFormData({
                          ...editFormData,
                          acao: e.target.value,
                        })
                      }
                      className="w-full px-4 py-2 rounded-xl border border-slate-200 text-sm focus:ring-2 focus:ring-blue-500 outline-none"
                    />
                  )}
                </div>
              </div>
              <button
                type="submit"
                className="w-full bg-blue-600 hover:bg-blue-700 text-white py-3 rounded-xl font-bold transition flex items-center justify-center space-x-2"
              >
                <span>Salvar AlteraÃ§Ãµes</span>
              </button>
            </form>
          </motion.div>
        </div>
      )}
    </div>
  );
}

function BasesView({
  bases,
  onToast,
  whatsappMessages,
  botConfig,
  onSendBot,
  onMassSendBot,
  gap,
  basesRenovacao,
  profile,
}: {
  bases: BaseEntry[];
  onToast: (m: string, t?: "success" | "error") => void;
  whatsappMessages: WhatsAppMessage[];
  botConfig: BotConfig;
  onSendBot: (tel: string, msg: string, contactName?: string) => void;
  onMassSendBot: (
    messages: { telefone: string; message: string; nome?: string }[],
  ) => void;
  gap: GapEntry[];
  basesRenovacao: BaseEntry[];
  profile: UserProfile;
}) {
  const handleContatoViaSales = async (contact: any, origem: string) => {
    try {
      await addDoc(collection(db, COLLECTIONS.SALES_CONTACTS), {
        contactId: contact.id,
        nome: contact.nome,
        telefone: contact.telefone,
        curso: contact.cursoInteresse || contact.curso || "NÃ£o informado",
        origem,
        createdAt: serverTimestamp(),
      });
      onToast("Contato via Sales registrado com sucesso!", "success");
    } catch (err: any) {
      console.error(err);
      onToast("Erro ao registrar Contato via Sales.", "error");
    }
  };
  
  const [formData, setFormData] = useState({
    nomeBase: "",
    nome: "",
    telefone: "",
    email: "",
    cpf: "",
    curso: "",
    produto: "GraduaÃ§Ã£o" as "GraduaÃ§Ã£o" | "TÃ©cnico" | "PÃ³s-graduaÃ§Ã£o",
    numeroOportunidade: "",
    semestre: "",
    periodo: "",
    metodologia: "",
    formaIngresso: "",
    numeroMatricula: "",
  });
  const [loading, setLoading] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [baseFilter, setBaseFilter] = useState<string[]>([]);
  const [statusFilter, setStatusFilter] = useState("");
  const [produtoFilter, setProdutoFilter] = useState("");
  const [cursoFilter, setCursoFilter] = useState("");
  const [semestreFilter, setSemestreFilter] = useState("");
  const [selectorOpen, setSelectorOpen] = useState(false);
  const [selectedEntry, setSelectedEntry] = useState<BaseEntry | null>(null);
  const [massSelectorOpen, setMassSelectorOpen] = useState(false);
  const [isAddMsgModalOpen, setIsAddMsgModalOpen] = useState(false);
  const [newMsgData, setNewMsgData] = useState({ modelName: "", texto: "" });
  const [invalidBaseIds, setInvalidBaseIds] = useState<Set<string>>(new Set());
  const [blockedFilter, setBlockedFilter] = useState<
    "all" | "blocked" | "unblocked"
  >("all");

  // New States for Sub-tabs and Candidates Editing
  const [basesSubTab, setBasesSubTab] = useState<
    "dashboard" | "lista" | "novo"
  >("dashboard");
  const [editingCandidate, setEditingCandidate] = useState<BaseEntry | null>(
    null,
  );
  const [isEditModalOpen, setIsEditModalOpen] = useState(false);
  const [editFormData, setEditFormData] = useState({
    nomeBase: "",
    nome: "",
    telefone: "",
    email: "",
    cpf: "",
    curso: "",
    produto: "GraduaÃ§Ã£o" as "GraduaÃ§Ã£o" | "TÃ©cnico" | "PÃ³s-graduaÃ§Ã£o",
    numeroOportunidade: "",
    semestre: "",
    periodo: "",
    metodologia: "",
    formaIngresso: "",
    numeroMatricula: "",
    status: "Pendente" as
      | "Pendente"
      | "Interessado"
      | "Convertido"
      | "NÃ£o tem interesse"
      | "Sem retorno"
      | "Contato via Sales",
  });

  // Memoized aggregations for Dashboard basic metrics
  const statsByBase = useMemo(() => {
    const groups: {
      [key: string]: {
        total: number;
        converted: number;
        interested: number;
        pending: number;
      };
    } = {};
    bases.forEach((b) => {
      const baseName = b.nomeBase || "Sem Nome";
      if (!groups[baseName]) {
        groups[baseName] = {
          total: 0,
          converted: 0,
          interested: 0,
          pending: 0,
        };
      }
      groups[baseName].total += 1;
      if (b.status === "Convertido") groups[baseName].converted += 1;
      if (b.status === "Interessado") groups[baseName].interested += 1;
      if (b.status === "Pendente") groups[baseName].pending += 1;
    });

    return Object.entries(groups)
      .map(([name, data]) => ({
        name,
        total: data.total,
        converted: data.converted,
        interested: data.interested,
        pending: data.pending,
        conversionRate:
          data.total > 0
            ? ((data.converted / data.total) * 100).toFixed(1)
            : "0",
      }))
      .sort((a, b) => b.total - a.total);
  }, [bases]);

  const statsByProduct = useMemo(() => {
    const groups: { [key: string]: number } = {
      GraduaÃ§Ã£o: 0,
      TÃ©cnico: 0,
      "PÃ³s-graduaÃ§Ã£o": 0,
    };
    bases.forEach((b) => {
      const p = b.produto || "GraduaÃ§Ã£o";
      if (groups[p] !== undefined) {
        groups[p] += 1;
      } else {
        groups[p] = 1;
      }
    });
    return Object.entries(groups).map(([name, count]) => ({
      name,
      count,
      percentage:
        bases.length > 0 ? ((count / bases.length) * 100).toFixed(1) : "0",
    }));
  }, [bases]);

  const statsByStatus = useMemo(() => {
    const groups: { [key: string]: number } = {
      Pendente: 0,
      Interessado: 0,
      Convertido: 0,
      "NÃ£o tem interesse": 0,
      "Sem retorno": 0,
      "Contato via Sales": 0,
    };
    bases.forEach((b) => {
      const s = b.status || "Pendente";
      if (groups[s] !== undefined) {
        groups[s] += 1;
      }
    });
    return Object.entries(groups).map(([name, count]) => ({
      name,
      count,
      percentage:
        bases.length > 0 ? ((count / bases.length) * 100).toFixed(1) : "0",
    }));
  }, [bases]);

  const handleEditSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingCandidate) return;

    setLoading(true);
    try {
      const cleanCpf = editFormData.cpf
        ? editFormData.cpf.replace(/\D/g, "")
        : "";
      const cleanTelefone = editFormData.telefone.replace(/\D/g, "");

      const updatedData = {
        ...editFormData,
        cpf: cleanCpf,
        telefone: cleanTelefone,
        updatedAt: serverTimestamp(),
      };

      await updateDoc(
        doc(db, COLLECTIONS.BASES, editingCandidate.id),
        updatedData,
      );

      // If conversion status toggled to Convertido, check and sync with GAP
      if (
        editFormData.status === "Convertido" &&
        editingCandidate.status !== "Convertido" &&
        !invalidBaseIds.has(editingCandidate.id)
      ) {
        const q = query(
          collection(db, COLLECTIONS.GAP),
          where("cpf", "==", cleanCpf || ""),
        );
        const snap = await getDocs(q);
        if (snap.empty && cleanCpf) {
          await addDoc(collection(db, COLLECTIONS.GAP), {
            nome: editFormData.nome,
            telefone: cleanTelefone,
            cpf: cleanCpf,
            produto: editFormData.produto,
            numeroOportunidade: editFormData.numeroOportunidade,
            curso: editFormData.curso,
            metodologia: editFormData.metodologia,
            formaIngresso: editFormData.formaIngresso,
            semestre: editFormData.semestre,
            matAcad: false,
            documentos: {},
            createdAt: serverTimestamp(),
          });
          onToast(
            "Candidato atualizado e enviado para o GAP (Convertido)!",
            "success",
          );
        } else {
          onToast("Status atualizado com sucesso!", "success");
        }
      } else {
        onToast("InformaÃ§Ãµes do candidato atualizadas com sucesso!", "success");
      }

      setIsEditModalOpen(false);
      setEditingCandidate(null);
    } catch (err: any) {
      onToast(err.message, "error");
    } finally {
      setLoading(false);
    }
  };

  const handleVerificacao = () => {
    const invalidIds = new Set<string>();
    bases.forEach((base) => {
      let match = false;

      if (
        gap.some(
          (g) =>
            (g.cpf &&
              base.cpf &&
              g.cpf.replace(/\D/g, "") === base.cpf.replace(/\D/g, "")) ||
            (g.telefone &&
              base.telefone &&
              g.telefone.replace(/\D/g, "") ===
                base.telefone.replace(/\D/g, "")) ||
            g.nome.toLowerCase().trim() === base.nome.toLowerCase().trim(),
        )
      ) {
        match = true;
      }

      if (
        !match &&
        basesRenovacao.some(
          (b) =>
            (b.cpf &&
              base.cpf &&
              b.cpf.replace(/\D/g, "") === base.cpf.replace(/\D/g, "")) ||
            (b.telefone &&
              base.telefone &&
              b.telefone.replace(/\D/g, "") ===
                base.telefone.replace(/\D/g, "")) ||
            b.nome.toLowerCase().trim() === base.nome.toLowerCase().trim(),
        )
      ) {
        match = true;
      }

      if (match) {
        invalidIds.add(base.id);
      }
    });
    setInvalidBaseIds(invalidIds);
    onToast(
      `VerificaÃ§Ã£o concluÃ­da: ${invalidIds.size} contatos jÃ¡ estÃ£o cadastrados em GAP/Base LÃ­quida.`,
      "success",
    );
  };

  const filteredBases = bases.filter((b) => {
    // Gestor Unidade filtering
    if (profile.role === "Gestor Unidade") {
      if (!profile.unidade || b.unidade !== profile.unidade) {
        return false;
      }
    }

    const matchesSearch = b.nome
      .toLowerCase()
      .includes(searchTerm.toLowerCase());
    const matchesBase =
      baseFilter.length === 0 || baseFilter.includes(b.nomeBase);
    const matchesStatus = !statusFilter || b.status === statusFilter;
    const matchesProduto = !produtoFilter || b.produto === produtoFilter;
    const matchesCurso =
      !cursoFilter || b.curso.toLowerCase().includes(cursoFilter.toLowerCase());
    const matchesSemestre =
      !semestreFilter ||
      (b.semestre &&
        b.semestre.toLowerCase().includes(semestreFilter.toLowerCase()));

    const isBlocked = invalidBaseIds.has(b.id);
    const matchesBlocked =
      blockedFilter === "all" ||
      (blockedFilter === "blocked" && isBlocked) ||
      (blockedFilter === "unblocked" && !isBlocked);

    return (
      matchesSearch &&
      matchesBase &&
      matchesStatus &&
      matchesProduto &&
      matchesCurso &&
      matchesSemestre &&
      matchesBlocked
    );
  });
  const uniqueBases = Array.from(new Set(bases.map((b) => b.nomeBase))).sort();
  const uniqueProdutos = ["GraduaÃ§Ã£o", "TÃ©cnico", "PÃ³s-graduaÃ§Ã£o"];
  const uniqueCursos = Array.from(new Set(bases.map((b) => b.curso))).sort();
  const uniqueSemestres = Array.from(
    new Set(bases.map((b) => b.semestre).filter(Boolean)),
  ).sort();

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();

    const cleanCpf = formData.cpf ? formData.cpf.replace(/\D/g, "") : "";
    const cleanTelefone = formData.telefone.replace(/\D/g, "");

    const isDuplicate = bases.some(
      (b) =>
        (cleanCpf && b.cpf === cleanCpf) ||
        (!cleanCpf && cleanTelefone && b.telefone === cleanTelefone),
    );

    if (isDuplicate) {
      onToast("Registro jÃ¡ existe na base (verificado CPF/Telefone).", "error");
      return;
    }

    setLoading(true);
    try {
      await addDoc(collection(db, COLLECTIONS.BASES), {
        ...formData,
        status: "Pendente",
        unidade: profile.unidade || "",
        promotorId: profile.uid,
        linkadoA: profile.linkadoA || null,
        createdAt: serverTimestamp(),
      });
      onToast("Registro salvo na base!");
      setFormData({
        nomeBase: "",
        nome: "",
        telefone: "",
        email: "",
        cpf: "",
        curso: "",
        produto: "GraduaÃ§Ã£o",
        numeroOportunidade: "",
        semestre: "",
        periodo: "",
        metodologia: "",
        formaIngresso: "",
        numeroMatricula: "",
      });
    } catch (err: any) {
      onToast(err.message, "error");
    } finally {
      setLoading(false);
    }
  };

  const handleAddCustomMessage = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newMsgData.texto.trim()) return;
    setLoading(true);
    try {
      await addDoc(collection(db, COLLECTIONS.WHATSAPP_MESSAGES), {
        tipo: "bases",
        texto: newMsgData.texto,
        nome: newMsgData.modelName || undefined,
        createdAt: serverTimestamp(),
      });
      onToast("Mensagem de base salva!");
      setNewMsgData({ modelName: "", texto: "" });
      setIsAddMsgModalOpen(false);
    } catch (err: any) {
      console.error("Erro ao salvar mensagem:", err);
      onToast(`Erro ao salvar mensagem: ${err.message}`, "error");
    } finally {
      setLoading(false);
    }
  };

  const handleInsertDefaultBasesMessages = async () => {
    try {
      const existing = whatsappMessages.filter((m) => m.tipo === "bases");
      if (existing.length > 0) {
        if (
          !window.confirm(
            "JÃ¡ existem mensagens para Bases. Deseja adicionar as mensagens padrÃµes mesmo assim?",
          )
        ) {
          return;
        }
      }

      const defaults = [
        "OlÃ¡ [nome], vi que vocÃª tem interesse no curso de [curso]. Vamos tirar suas dÃºvidas?",
        "Oi [nome], aqui Ã© da faculdade! Recebemos sua solicitaÃ§Ã£o sobre o curso de [curso]. Qual o melhor horÃ¡rio para conversarmos?",
        "Tudo bem, [nome]? Preparamos uma oferta especial para vocÃª comeÃ§ar o curso de [curso] ainda este semestre! Vamos lÃ¡?",
      ];

      for (const texto of defaults) {
        await addDoc(collection(db, COLLECTIONS.WHATSAPP_MESSAGES), {
          tipo: "bases",
          texto,
          createdAt: serverTimestamp(),
        });
      }
      onToast("Mensagens padrÃµes de base inseridas!");
    } catch (err: any) {
      onToast("Erro ao inserir mensagens padrÃµes.", "error");
    }
  };

  const [selectedEntries, setSelectedEntries] = useState<string[]>([]);

  const handleBulkDelete = async () => {
    if (selectedEntries.length === 0) return;
    if (
      window.confirm(
        `Deseja excluir ${selectedEntries.length} registros selecionados?`,
      )
    ) {
      try {
        for (const id of selectedEntries) {
          await deleteDoc(doc(db, COLLECTIONS.BASES, id));
        }
        onToast(`${selectedEntries.length} registros removidos.`);
        setSelectedEntries([]);
      } catch (err: any) {
        onToast("Erro ao excluir registros.", "error");
      }
    }
  };

  const toggleSelect = (id: string, checked: boolean) => {
    if (checked) {
      setSelectedEntries([...selectedEntries, id]);
    } else {
      setSelectedEntries(selectedEntries.filter((s) => s !== id));
    }
  };

  const toggleSelectAll = (checked: boolean) => {
    if (checked) {
      setSelectedEntries(
        filteredBases.filter((b) => !invalidBaseIds.has(b.id)).map((b) => b.id),
      );
    } else {
      setSelectedEntries([]);
    }
  };

  const handleStatusChange = async (entry: BaseEntry, status: string) => {
    try {
      await updateDoc(doc(db, COLLECTIONS.BASES, entry.id), { status });

      if (status === "Convertido" && !invalidBaseIds.has(entry.id)) {
        // Logic for transferring to GAP
        const q = query(
          collection(db, COLLECTIONS.GAP),
          where("cpf", "==", entry.cpf || ""),
        );
        const snap = await getDocs(q);
        if (snap.empty && entry.cpf) {
          await addDoc(collection(db, COLLECTIONS.GAP), {
            nome: entry.nome,
            telefone: entry.telefone,
            cpf: entry.cpf,
            produto: entry.produto,
            numeroOportunidade: entry.numeroOportunidade,
            curso: entry.curso,
            metodologia: entry.metodologia,
            formaIngresso: entry.formaIngresso,
            semestre: entry.semestre,
            matAcad: false,
            documentos: {},
            createdAt: serverTimestamp(),
          });
          onToast("Candidato convertido e enviado para GAP!");
        } else {
          onToast("Status atualizado!");
        }
      } else {
        onToast("Status da base atualizado!");
      }
    } catch (err: any) {
      onToast(err.message, "error");
    }
  };

  const handleDeleteBase = async (id: string) => {
    if (window.confirm("Deseja excluir este registro da base?")) {
      try {
        await deleteDoc(doc(db, COLLECTIONS.BASES, id));
        onToast("Registro removido.");
      } catch (err: any) {
        onToast("Erro ao excluir registro.", "error");
      }
    }
  };

  const handleExport = () => {
    const data = filteredBases.map((b) => ({
      Nome: b.nome,
      Telefone: b.telefone,
      Email: b.email || "",
      CPF: b.cpf || "",
      Curso: b.curso,
      Produto: b.produto || "GraduaÃ§Ã£o",
      "NÂº Oportunidade": b.numeroOportunidade || "",
      Semestre: b.semestre || "",
      Periodo: b.periodo || "",
      Metodologia: b.metodologia || "",
      "Forma de Ingresso": b.formaIngresso || "",
      "NÂº MatrÃ­cula": b.numeroMatricula || "",
      Base: b.nomeBase,
      Status: b.status,
      Data: b.createdAt?.seconds
        ? new Date(b.createdAt.seconds * 1000).toLocaleDateString()
        : "",
    }));
    exportToExcel(data, "Base_Candidatos");
  };

  const handleExportMalaDireta = () => {
    const data = filteredBases.map((b) => ({
      Nome: b.nome,
      Email: b.email || "",
    }));
    exportToExcel(data, "Mala_Direta_Bases");
  };

  const handleExportSMS = () => {
    const data = filteredBases.map((b) => {
      let tel = b.telefone.replace(/\D/g, "");
      if (tel.length > 0 && !tel.startsWith("55")) {
        tel = "55" + tel;
      }
      return { Telefone: tel };
    });
    exportToCSV(data, "SMS_Bases");
  };

  const handleImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    importFromExcel(file, async (data) => {
      try {
        const getVal = (row: any, ...keys: string[]) => {
          const rowKeys = Object.keys(row);
          for (const key of keys) {
            const foundKey = rowKeys.find(
              (k) => k.toLowerCase() === key.toLowerCase(),
            );
            if (foundKey && row[foundKey] !== undefined) return row[foundKey];
          }
          return undefined;
        };

        const normalizeProduto = (val: string) => {
          if (!val) return "GraduaÃ§Ã£o";
          const lower = val.trim().toLowerCase();
          if (lower.includes("gradua")) return "GraduaÃ§Ã£o";
          if (lower.includes("tecnic") || lower.includes("tÃ©cnic"))
            return "TÃ©cnico";
          if (lower.includes("pos") || lower.includes("pÃ³s"))
            return "PÃ³s-graduaÃ§Ã£o";
          return val;
        };

        const normalizeMetodologia = (val: string) => {
          if (!val) return "";
          const lower = val.trim().toLowerCase();
          if (lower === "ead") return "EAD";
          if (lower === "presencial") return "Presencial";
          if (lower === "semipresencial") return "Semipresencial";
          if (lower === "flex") return "Flex";
          if (lower === "hibrido" || lower === "hÃ­brido") return "HÃ­brido";
          if (lower === "digital") return "Digital";
          return val;
        };

        const normalizeStatusBase = (val: string) => {
          if (!val) return "Pendente";
          const lower = val.trim().toLowerCase();
          if (lower === "pendente") return "Pendente";
          if (lower === "matriculado") return "Matriculado";
          if (
            lower === "ligacao efetuada" ||
            lower === "ligaÃ§Ã£o efetuada" ||
            lower.includes("liga")
          )
            return "LigaÃ§Ã£o Efetuada";
          if (lower === "sem interesse" || lower.includes("sem inter"))
            return "Sem Interesse";
          return val.charAt(0).toUpperCase() + val.slice(1);
        };

        const batch = data.map((item) => ({
          nome: String(getVal(item, "Nome", "nome") || "").trim(),
          telefone: String(getVal(item, "Telefone", "telefone") || "").replace(
            /\D/g,
            "",
          ),
          cpf: String(getVal(item, "CPF", "cpf") || "").replace(/\D/g, ""),
          curso: String(getVal(item, "Curso", "curso") || "").trim(),
          produto: normalizeProduto(
            String(getVal(item, "Produto", "produto") || ""),
          ),
          numeroOportunidade: String(
            getVal(
              item,
              "NÂº Oportunidade",
              "numeroOportunidade",
              "oportunidade",
            ) || "",
          ).trim(),
          semestre: String(getVal(item, "Semestre", "semestre") || "").trim(),
          periodo: String(
            getVal(item, "Periodo", "periodo", "perÃ­odo") || "",
          ).trim(),
          metodologia: normalizeMetodologia(
            String(getVal(item, "Metodologia", "metodologia") || ""),
          ),
          formaIngresso: String(
            getVal(item, "Forma de Ingresso", "formaIngresso", "ingresso") ||
              "",
          ).trim(),
          numeroMatricula: String(
            getVal(
              item,
              "NÂº MatrÃ­cula",
              "numeroMatricula",
              "matricula",
              "matrÃ­cula",
            ) || "",
          ).trim(),
          nomeBase: String(
            getVal(item, "Base", "nomeBase") || "Importado",
          ).trim(),
          status: normalizeStatusBase(
            String(getVal(item, "Status", "status") || ""),
          ),
          createdAt: serverTimestamp(),
        }));

        let imported = 0;
        let skipped = 0;
        const insertedCpfs = new Set();
        const insertedTels = new Set();

        for (const entry of batch) {
          const isDupCpf =
            entry.cpf &&
            (bases.some((b) => b.cpf === entry.cpf) ||
              insertedCpfs.has(entry.cpf));
          const isDupTel =
            entry.telefone &&
            (bases.some((b) => b.telefone === entry.telefone) ||
              insertedTels.has(entry.telefone));

          if (!isDupCpf && !isDupTel) {
            await addDoc(collection(db, COLLECTIONS.BASES), entry);
            if (entry.cpf) insertedCpfs.add(entry.cpf);
            if (entry.telefone) insertedTels.add(entry.telefone);
            imported++;
          } else {
            skipped++;
          }
        }
        onToast(
          `${imported} registros importados com sucesso! ${skipped > 0 ? `${skipped} ignorados por duplicidade.` : ""}`,
        );
      } catch (err: any) {
        onToast("Erro ao importar dados.", "error");
      }
    });
  };

  return (
    <div className="space-y-6">
      {/* Header and Actions */}
      <div className="flex flex-col md:flex-row justify-between items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-800 flex items-center gap-2">
            <Database className="text-blue-600" size={28} />
            Acompanhamento de Bases
          </h2>
          <p className="text-sm text-slate-500">
            Gerencie e analise as bases de captaÃ§Ã£o de candidatos da sua
            unidade.
          </p>
        </div>
        <div className="flex flex-wrap gap-2">
          {[ROLES.ADMIN_MASTER, ROLES.LIDER_FDV].includes(profile.role) && (
            <button
              onClick={handleVerificacao}
              className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold shadow-sm"
              title="Verificar se contatos existem no GAP ou Base LÃ­quida"
            >
              <Search size={18} />
              <span>VerificaÃ§Ã£o</span>
            </button>
          )}
          <button
            onClick={() => setIsAddMsgModalOpen(true)}
            className="bg-emerald-50 text-emerald-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-emerald-100 transition-all text-sm font-bold shadow-sm"
          >
            <Plus size={18} />
            <span>Inserir Mensagens</span>
          </button>
          <button
            onClick={handleInsertDefaultBasesMessages}
            className="bg-slate-50 text-slate-400 px-3 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-100 transition-all text-[10px] font-bold shadow-sm"
            title="Inserir Mensagens PadrÃµes"
          >
            <MessageSquare size={14} />
          </button>
          <label className="bg-blue-50 text-blue-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-blue-100 transition-all text-sm font-bold cursor-pointer shadow-sm">
            <Upload size={18} />
            <span>Importar</span>
            <input
              type="file"
              accept=".xlsx, .xls"
              onChange={handleImport}
              className="hidden"
            />
          </label>
          <button
            onClick={handleExport}
            className="bg-slate-100 text-slate-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-slate-200 transition-all text-sm font-bold shadow-sm"
          >
            <Download size={18} />
            <span>Exportar Excel</span>
          </button>
          <button
            onClick={handleExportMalaDireta}
            className="bg-emerald-50 text-emerald-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-emerald-100 transition-all text-sm font-bold shadow-sm"
          >
            <Mail size={18} />
            <span>Mala Direta</span>
          </button>
          <button
            onClick={handleExportSMS}
            className="bg-orange-50 text-orange-600 px-4 py-2 rounded-xl flex items-center space-x-2 hover:bg-orange-100 transition-all text-sm font-bold shadow-sm"
          >
            <MessageSquare size={18} />
            <span>SMS (CSV)</span>
          </button>
        </div>
      </div>

      {/* Elegant Sub-tabs */}
      <div className="flex border-b border-slate-100 gap-2 overflow-x-auto">
        <button
          onClick={() => setBasesSubTab("dashboard")}
          className={cn(
            "px-5 py-3 text-sm font-semibold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap",
            basesSubTab === "dashboard"
              ? "border-b-2 border-blue-600 text-blue-600 font-bold"
              : "border-b-2 border-transparent text-slate-500 hover:text-slate-800",
          )}
        >
          <LayoutDashboard size={16} />
          <span>Painel Geral (Dashboard)</span>
        </button>
        <button
          onClick={() => setBasesSubTab("lista")}
          className={cn(
            "px-5 py-3 text-sm font-semibold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap",
            basesSubTab === "lista"
              ? "border-b-2 border-blue-600 text-blue-600 font-bold"
              : "border-b-2 border-transparent text-slate-500 hover:text-slate-800",
          )}
        >
          <Database size={16} />
          <span>Lista de Candidatos</span>
        </button>
        <button
          onClick={() => setBasesSubTab("novo")}
          className={cn(
            "px-5 py-3 text-sm font-semibold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap",
            basesSubTab === "novo"
              ? "border-b-2 border-blue-600 text-blue-600 font-bold"
              : "border-b-2 border-transparent text-slate-500 hover:text-slate-800",
          )}
        >
          <UserPlus size={16} />
          <span>Novo Registro</span>
        </button>
      </div>

      {/* Dashboard Sub-tab */}
      {basesSubTab === "dashboard" && (
        <div className="space-y-6" id="bases-dashboard-view">
          {/* Main Hero KPI Stats */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm flex items-center gap-4">
              <div className="p-3.5 bg-blue-50 text-blue-600 rounded-xl">
                <Users size={24} />
              </div>
              <div>
                <span className="text-xs font-bold text-slate-400 uppercase tracking-wider block">
                  Total de Cadastros
                </span>
                <span className="text-2xl font-black text-slate-800">
                  {bases.length}
                </span>
              </div>
            </div>

            <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm flex items-center gap-4">
              <div className="p-3.5 bg-emerald-50 text-emerald-600 rounded-xl">
                <CheckCircle2 size={24} />
              </div>
              <div>
                <span className="text-xs font-bold text-emerald-500 uppercase tracking-wider block">
                  Convertidos
                </span>
                <div className="flex items-baseline gap-2">
                  <span className="text-2xl font-black text-slate-800">
                    {bases.filter((b) => b.status === "Convertido").length}
                  </span>
                  <span className="text-xs font-bold text-emerald-600">
                    (
                    {bases.length > 0
                      ? (
                          (bases.filter((b) => b.status === "Convertido")
                            .length /
                            bases.length) *
                          100
                        ).toFixed(1)
                      : "0"}
                    %)
                  </span>
                </div>
              </div>
            </div>

            <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm flex items-center gap-4">
              <div className="p-3.5 bg-blue-50 text-blue-500 rounded-xl">
                <TrendingUp size={24} />
              </div>
              <div>
                <span className="text-xs font-bold text-blue-500 uppercase tracking-wider block">
                  Interessados
                </span>
                <div className="flex items-baseline gap-2">
                  <span className="text-2xl font-black text-slate-800">
                    {bases.filter((b) => b.status === "Interessado").length}
                  </span>
                  <span className="text-xs font-bold text-blue-600">
                    (
                    {bases.length > 0
                      ? (
                          (bases.filter((b) => b.status === "Interessado")
                            .length /
                            bases.length) *
                          100
                        ).toFixed(1)
                      : "0"}
                    %)
                  </span>
                </div>
              </div>
            </div>

            <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm flex items-center gap-4">
              <div className="p-3.5 bg-amber-50 text-amber-600 rounded-xl">
                <Clock size={24} />
              </div>
              <div>
                <span className="text-xs font-bold text-amber-500 uppercase tracking-wider block">
                  Pendentes
                </span>
                <div className="flex items-baseline gap-2">
                  <span className="text-2xl font-black text-slate-800">
                    {bases.filter((b) => b.status === "Pendente").length}
                  </span>
                  <span className="text-xs font-bold text-amber-600">
                    (
                    {bases.length > 0
                      ? (
                          (bases.filter((b) => b.status === "Pendente").length /
                            bases.length) *
                          100
                        ).toFixed(1)
                      : "0"}
                    %)
                  </span>
                </div>
              </div>
            </div>
          </div>

          {/* 2-Column Bento Breakdown */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* Column 1: Performance por Base */}
            <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
              <h3 className="text-base font-bold text-slate-800 mb-4 flex items-center gap-2">
                <Database size={18} className="text-blue-500" />
                Desempenho por Base de Origem
              </h3>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-100 text-slate-400 font-bold uppercase pb-2">
                      <th className="pb-2">Nome da Base</th>
                      <th className="pb-2 text-center">Registros</th>
                      <th className="pb-2 text-center">ConversÃµes</th>
                      <th className="pb-2 text-right">ConversÃ£o (%)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    {statsByBase.length === 0 ? (
                      <tr>
                        <td
                          colSpan={4}
                          className="py-4 text-center text-slate-400 italic"
                        >
                          Nenhuma base registrada ainda.
                        </td>
                      </tr>
                    ) : (
                      statsByBase.slice(0, 10).map((b) => (
                        <tr key={b.name} className="hover:bg-slate-50/50">
                          <td className="py-3 font-semibold text-slate-700">
                            {b.name}
                          </td>
                          <td className="py-3 text-center font-bold text-slate-600">
                            {b.total}
                          </td>
                          <td className="py-3 text-center text-emerald-600 font-bold">
                            {b.converted}
                          </td>
                          <td className="py-3 text-right">
                            <span className="inline-block px-2 py-0.5 rounded-full font-black bg-emerald-50 text-emerald-700 text-[10px]">
                              {b.conversionRate}%
                            </span>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Column 2: Status & Product distributions */}
            <div className="space-y-6">
              {/* Distribution of Statuses */}
              <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
                <h3 className="text-base font-bold text-slate-800 mb-4 flex items-center gap-2">
                  <Target size={18} className="text-blue-500" />
                  DistribuiÃ§Ã£o de Status dos Candidatos
                </h3>
                <div className="space-y-3">
                  {statsByStatus.map((s) => (
                    <div key={s.name} className="space-y-1">
                      <div className="flex justify-between text-xs font-semibold">
                        <span className="text-slate-600 flex items-center gap-1.5">
                          <span
                            className={cn(
                              "w-2 h-2 rounded-full",
                              s.name === "Pendente" && "bg-slate-400",
                              s.name === "Interessado" && "bg-blue-400",
                              s.name === "Convertido" && "bg-emerald-400",
                              s.name === "NÃ£o tem interesse" && "bg-rose-400",
                              s.name === "Sem retorno" && "bg-orange-400",
                              s.name === "Contato via Sales" && "bg-purple-400",
                            )}
                          />
                          {s.name}
                        </span>
                        <span className="text-slate-800 font-bold">
                          {s.count}{" "}
                          <span className="text-slate-400 font-normal">
                            ({s.percentage}%)
                          </span>
                        </span>
                      </div>
                      <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                        <div
                          className={cn(
                            "h-full rounded-full transition-all",
                            s.name === "Pendente" && "bg-slate-400",
                            s.name === "Interessado" && "bg-blue-400",
                            s.name === "Convertido" && "bg-emerald-400",
                            s.name === "NÃ£o tem interesse" && "bg-rose-400",
                            s.name === "Sem retorno" && "bg-orange-400",
                              s.name === "Contato via Sales" && "bg-purple-400",
                          )}
                          style={{ width: `${s.percentage}%` }}
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Distribution of Products */}
              <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
                <h3 className="text-base font-bold text-slate-800 mb-4 flex items-center gap-2">
                  <GraduationCap size={18} className="text-blue-500" />
                  DistribuiÃ§Ã£o por Produto AcadÃªmico
                </h3>
                <div className="space-y-3">
                  {statsByProduct.map((p) => (
                    <div key={p.name} className="space-y-1">
                      <div className="flex justify-between text-xs font-semibold">
                        <span className="text-slate-600">{p.name}</span>
                        <span className="text-slate-800 font-bold">
                          {p.count}{" "}
                          <span className="text-slate-400 font-normal">
                            ({p.percentage}%)
                          </span>
                        </span>
                      </div>
                      <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                        <div
                          className="h-full bg-blue-500 rounded-full transition-all"
                          style={{ width: `${p.percentage}%` }}
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* New Cadastro Sub-tab */}
      {basesSubTab === "novo" && (
        <div className="max-w-xl mx-auto">
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
            <h3 className="text-xl font-bold text-slate-900 mb-4">
              Novo Registro em Base
            </h3>
            <form onSubmit={handleSubmit} className="space-y-4">
              <input
                placeholder="Nome da Base (Ex: Junho 2024)"
                required
                value={formData.nomeBase}
                onChange={(e) =>
                  setFormData({ ...formData, nomeBase: e.target.value })
                }
                className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
              />
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="Nome"
                  required
                  value={formData.nome}
                  onChange={(e) =>
                    setFormData({ ...formData, nome: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
                <input
                  placeholder="Telefone"
                  required
                  value={formData.telefone}
                  onChange={(e) =>
                    setFormData({
                      ...formData,
                      telefone: formatPhone(e.target.value),
                    })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="Email (Opcional)"
                  type="email"
                  value={formData.email}
                  onChange={(e) =>
                    setFormData({ ...formData, email: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
                <input
                  placeholder="CPF"
                  value={formData.cpf}
                  onChange={(e) =>
                    setFormData({ ...formData, cpf: formatCPF(e.target.value) })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="NÂ° Oportunidade"
                  required
                  value={formData.numeroOportunidade}
                  onChange={(e) =>
                    setFormData({
                      ...formData,
                      numeroOportunidade: e.target.value,
                    })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="Semestre"
                  required
                  value={formData.semestre}
                  onChange={(e) =>
                    setFormData({ ...formData, semestre: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
                <select
                  value={formData.produto}
                  onChange={(e) =>
                    setFormData({ ...formData, produto: e.target.value as any })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                >
                  {uniqueProdutos.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))}
                </select>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="Metodologia"
                  required
                  value={formData.metodologia}
                  onChange={(e) =>
                    setFormData({ ...formData, metodologia: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
                <input
                  placeholder="Forma de Ingresso"
                  required
                  value={formData.formaIngresso}
                  onChange={(e) =>
                    setFormData({ ...formData, formaIngresso: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <input
                  placeholder="PerÃ­odo"
                  value={formData.periodo}
                  onChange={(e) =>
                    setFormData({ ...formData, periodo: e.target.value })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
                <input
                  placeholder="NÂº MatrÃ­cula"
                  value={formData.numeroMatricula}
                  onChange={(e) =>
                    setFormData({
                      ...formData,
                      numeroMatricula: e.target.value,
                    })
                  }
                  className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
                />
              </div>
              <input
                placeholder="Curso"
                required
                value={formData.curso}
                onChange={(e) =>
                  setFormData({ ...formData, curso: e.target.value })
                }
                className="w-full px-4 py-2 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 outline-none"
              />
              <button
                type="submit"
                disabled={loading}
                className="w-full bg-amber-600 hover:bg-amber-700 text-white font-bold py-3 rounded-xl transition-all disabled:opacity-50"
              >
                {loading ? "Salvando..." : "Adicionar Ã  Base"}
              </button>
            </form>
          </div>
        </div>
      )}

      {/* Candidates List Sub-tab */}
      {basesSubTab === "lista" && (
        <div className="bg-white rounded-3xl shadow-sm border border-slate-100 overflow-hidden">
          <div className="p-6 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <h3 className="text-xl font-bold text-slate-900">
              Bases a Trabalhar
            </h3>
            <div className="flex flex-wrap gap-2">
              <div className="relative">
                <Search
                  className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"
                  size={16}
                />
                <input
                  type="text"
                  placeholder="Buscar por nome..."
                  className="pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500 w-48"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                />
              </div>
              <MultiSelect
                options={uniqueBases}
                selectedValues={baseFilter}
                onChange={setBaseFilter}
                placeholder="Todas as Bases"
                allLabel="Todas as Bases"
              />
              <select
                className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                value={produtoFilter}
                onChange={(e) => setProdutoFilter(e.target.value)}
              >
                <option value="">Todos os Produtos</option>
                {uniqueProdutos.map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
              <select
                className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                value={cursoFilter}
                onChange={(e) => setCursoFilter(e.target.value)}
              >
                <option value="">Todos os Cursos</option>
                {uniqueCursos.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
              <select
                className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                value={semestreFilter}
                onChange={(e) => setSemestreFilter(e.target.value)}
              >
                <option value="">Todos os Semestres</option>
                {uniqueSemestres.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
              <select
                className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                value={statusFilter}
                onChange={(e) => setStatusFilter(e.target.value)}
              >
                <option value="">Todos Status</option>
                <option value="Pendente">Pendente</option>
                <option value="Interessado">Interessado</option>
                <option value="Convertido">Convertido</option>
                <option value="NÃ£o tem interesse">NÃ£o tem interesse</option>
                <option value="Sem retorno">Sem retorno</option>
<option value="Contato via Sales">Contato via Sales</option>
              </select>
              <select
                className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:ring-2 focus:ring-blue-500"
                value={blockedFilter}
                onChange={(e) => setBlockedFilter(e.target.value as any)}
              >
                <option value="all">VerificaÃ§Ã£o: Todos</option>
                <option value="blocked">VerificaÃ§Ã£o: Bloqueados</option>
                <option value="unblocked">VerificaÃ§Ã£o: Ativos</option>
              </select>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left">
              <thead>
                <tr className="bg-slate-50 text-slate-500 text-xs font-bold uppercase tracking-wider">
                  <th className="px-6 py-4 w-12 text-center">#</th>
                  <th className="px-6 py-4 w-12">
                    <input
                      type="checkbox"
                      checked={
                        filteredBases.filter((b) => !invalidBaseIds.has(b.id))
                          .length > 0 &&
                        selectedEntries.length ===
                          filteredBases.filter((b) => !invalidBaseIds.has(b.id))
                            .length
                      }
                      onChange={(e) => toggleSelectAll(e.target.checked)}
                    />
                  </th>
                  <th className="px-6 py-4">Nome</th>
                  <th className="px-6 py-4">Base</th>
                  <th className="px-6 py-4">Status</th>
                  <th className="px-6 py-4 flex items-center gap-4">
                    {selectedEntries.length > 0 && (
                      <button
                        onClick={handleBulkDelete}
                        className="text-rose-600 font-bold hover:underline"
                      >
                        excluir selecionados
                      </button>
                    )}
                    {selectedEntries.length > 0 && botConfig.url && (
                      <button
                        onClick={() => setMassSelectorOpen(true)}
                        className="text-blue-600 font-bold hover:underline py-1 px-2 bg-blue-50 rounded-lg flex items-center gap-1"
                      >
                        <Bot size={14} /> Em Massa
                      </button>
                    )}
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredBases.map((entry, index) => (
                  <tr
                    key={entry.id}
                    className={cn(
                      "hover:bg-slate-50/50 transition-all",
                      invalidBaseIds.has(entry.id) && "bg-rose-50/50",
                    )}
                  >
                    <td className="px-6 py-4 text-center font-bold text-slate-400 text-xs">
                      {index + 1}
                    </td>
                    <td className="px-6 py-4">
                      <input
                        type="checkbox"
                        disabled={invalidBaseIds.has(entry.id)}
                        checked={selectedEntries.includes(entry.id)}
                        onChange={(e) =>
                          !invalidBaseIds.has(entry.id) &&
                          toggleSelect(entry.id, e.target.checked)
                        }
                      />
                    </td>
                    <td className="px-6 py-4">
                      <div className="flex flex-col">
                        <span className="font-bold text-slate-900">
                          {entry.nome}
                        </span>
                        <span className="text-xs text-slate-500">
                          {entry.curso}
                        </span>
                        <div className="flex items-center space-x-2 mt-1 flex-wrap gap-y-1">
                          {entry.telefone && (
                            <span className="text-[10px] text-slate-400 font-bold">
                              {entry.telefone}
                            </span>
                          )}
                          {entry.cpf && (
                            <span className="text-[10px] text-slate-500 font-bold px-2 py-0.5 bg-slate-100 rounded-full">
                              CPF: {formatCPF(entry.cpf)}
                            </span>
                          )}
                          {entry.semestre && (
                            <span className="text-[10px] text-blue-500 font-bold px-2 py-0.5 bg-blue-50 rounded-full">
                              {entry.semestre}
                            </span>
                          )}
                          {entry.periodo && (
                            <span className="text-[10px] text-purple-500 font-bold px-2 py-0.5 bg-purple-50 rounded-full">
                              {entry.periodo}
                            </span>
                          )}
                        </div>
                      </div>
                    </td>
                    <td className="px-6 py-4 text-sm text-slate-600">
                      {entry.nomeBase}
                    </td>
                    <td className="px-6 py-4">
                      <select
                        value={entry.status}
                        onChange={(e) =>
                          handleStatusChange(entry, e.target.value)
                        }
                        className={cn(
                          "px-2 py-1 rounded-lg text-xs font-bold outline-none border-none",
                          entry.status === "Pendente" &&
                            "bg-slate-100 text-slate-600",
                          entry.status === "Interessado" &&
                            "bg-blue-100 text-blue-600",
                          entry.status === "Convertido" &&
                            "bg-emerald-100 text-emerald-600",
                          entry.status === "NÃ£o tem interesse" &&
                            "bg-rose-100 text-rose-600",
                          entry.status === "Sem retorno" &&
                            "bg-orange-100 text-orange-600",
                          entry.status === "Contato via Sales" &&
                            "bg-purple-100 text-purple-600",
                        )}
                      >
                        <option value="Pendente">Pendente</option>
                        <option value="Interessado">Interessado</option>
                        <option value="Convertido">Convertido</option>
                        <option value="NÃ£o tem interesse">
                          NÃ£o tem interesse
                        </option>
                        <option value="Sem retorno">Sem retorno</option>
<option value="Contato via Sales">Contato via Sales</option>
                      </select>
                    </td>
                    <td className="px-6 py-4 flex items-center space-x-2">
                      {!invalidBaseIds.has(entry.id) && (
                        <button
                          onClick={() => {
                            setSelectedEntry(entry);
                            setSelectorOpen(true);
                          }}
                          className="text-emerald-600 font-bold text-sm flex items-center space-x-1 hover:text-emerald-700"
                        >
                          <MessageSquare size={14} />
                          <span>WhatsApp</span>
                        </button>
                      )}
                      <button
                        onClick={() => handleContatoViaSales(entry, entry.nomeBase || 'Bases')}
                        className="text-sky-600 font-bold text-sm flex items-center space-x-1 hover:text-sky-700 bg-sky-50 px-2 py-1 rounded-lg ml-2"
                        title="Registrar Contato via Sales"
                      >
                        <PhoneOutgoing size={14} />
                        <span>Sales</span>
                      </button>
                      <button
                        onClick={() => {
                          setEditingCandidate(entry);
                          setEditFormData({
                            nomeBase: entry.nomeBase || "",
                            nome: entry.nome || "",
                            telefone: entry.telefone || "",
                            email: entry.email || "",
                            cpf: entry.cpf || "",
                            curso: entry.curso || "",
                            produto: entry.produto || "GraduaÃ§Ã£o",
                            numeroOportunidade: entry.numeroOportunidade || "",
                            semestre: entry.semestre || "",
                            periodo: entry.periodo || "",
                            metodologia: entry.metodologia || "",
                            formaIngresso: entry.formaIngresso || "",
                            numeroMatricula: entry.numeroMatricula || "",
                            status: entry.status || "Pendente",
                          });
                          setIsEditModalOpen(true);
                        }}
                        className="text-blue-500 hover:text-blue-700 p-2 hover:bg-blue-50 rounded-lg transition-all"
                        title="Editar Candidato"
                      >
                        <Edit2 size={16} />
                      </button>
                      <button
                        onClick={() => handleDeleteBase(entry.id)}
                        className="text-rose-400 hover:text-rose-600 p-2 hover:bg-rose-50 rounded-lg transition-all"
                      >
                        <Trash2 size={16} />
                      </button>
                    </td>
                  </tr>
                ))}
                {filteredBases.length === 0 && (
                  <tr>
                    <td
                      colSpan={6}
                      className="px-6 py-12 text-center text-slate-400 italic"
                    >
                      Nenhum registro encontrado com os filtros aplicados.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Editing Candidate Modal */}
      {isEditModalOpen && editingCandidate && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-sm p-4 overflow-y-auto">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-2xl overflow-hidden my-8 animate-in fade-in zoom-in duration-200">
            {/* Modal Header */}
            <div className="flex justify-between items-center p-6 border-b border-slate-100">
              <h3 className="text-lg font-bold text-slate-800 flex items-center gap-2">
                <Edit2 size={20} className="text-blue-600" />
                Editar Candidato
              </h3>
              <button
                onClick={() => {
                  setIsEditModalOpen(false);
                  setEditingCandidate(null);
                }}
                className="text-slate-400 hover:text-slate-600 p-1 rounded-lg hover:bg-slate-100 transition-colors"
              >
                <X size={20} />
              </button>
            </div>

            {/* Modal Form */}
            <form onSubmit={handleEditSubmit} className="p-6 space-y-4">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="md:col-span-2">
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Nome da Base *
                  </label>
                  <input
                    type="text"
                    required
                    value={editFormData.nomeBase}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        nomeBase: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                    placeholder="Ex: Junho 2024"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Nome do Candidato *
                  </label>
                  <input
                    type="text"
                    required
                    value={editFormData.nome}
                    onChange={(e) =>
                      setEditFormData({ ...editFormData, nome: e.target.value })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Telefone *
                  </label>
                  <input
                    type="text"
                    required
                    value={editFormData.telefone}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        telefone: formatPhone(e.target.value),
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    E-mail (Opcional)
                  </label>
                  <input
                    type="email"
                    value={editFormData.email}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        email: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                    placeholder="exemplo@gmail.com"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    CPF
                  </label>
                  <input
                    type="text"
                    value={editFormData.cpf}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        cpf: formatCPF(e.target.value),
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    NÂº Oportunidade
                  </label>
                  <input
                    type="text"
                    value={editFormData.numeroOportunidade}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        numeroOportunidade: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Curso *
                  </label>
                  <input
                    type="text"
                    required
                    value={editFormData.curso}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        curso: e.target.value,
                      })
                    }
                    className="w-full px-4 py-2.5 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-blue-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1">
                    Produto *
                  </label>
                  <select
                    value={editFormData.produto}
                    onChange={(e) =>
                      setEditFormData({
                        ...editFormData,
                        produto: e.target.value as any,
                      })
                    }
                xœì½ËrI’ xçWb³³#2 ÀGvu À,t‘– ³v!À“áQîx"{9Ìaæ¼2[Û+ÒÒ-R"#Ò2—>6ÿd¿`>aUí©öðG H³+]2‰ps{ª©©©ª©©2ÆØ0ŠâM4Ž×:K'³4eÓË¥Çlzµô°ÿ„åÙl2ŠGK—);ÎòQœË?KE•ñÒÃ•VÆ—åR1f'ÙpV²Y™&“xi’Mb™$K§³xé	8>]º8KÊ¸ó€yÏó@c×³IòûY¼—g£Y™ýq4ív§=¶öœuƒ{–MË$›°ñÕÚõô†GÐ<þ
·À[™ÞTU¶,j—íõBåž-qK¿Ì³åQrþüŸÎ“5¥ÑqœÒ‰:N³áGøË <)—Ž³t$§‚Ïz|¼´Ú	÷y?ÇE™Çì›`×y‹Á¾$“é¬VY^M¡kØ…ÐÄ2–Ç¿Ÿ%y<
~”Ó’òe–·¢2ê²áYÉ&›gÑä
ucÄ„Š©+âr›TÚ½®œþ~¿O›_¬Ì¨ú5`q¿ŒòÓ¸ìóîW•¸é?„‡õÙ—ch²–¿L¤Ý‹óOÊFÙgCÙVNã<>|iH)»õN²Ï‹“¯ãÀžf§IôgEË±éÇ—†š¤k¿ 'û¼è‰³±QÌv&§y\^Úy‚½Q=ùÒÐÔêÜ/ˆÊ>/¢¾ù·e¯£6øá,ýó’ÒÉlçv&Á¾|ixêtïLeŸYt*£rV°QÆ6£É(Ee6·%DÃö’oòKCDÑ+ÿXT°hrõóDÃ[è&”¢AÌ[g/†>M ‚çêW½òÀ)¾pŠFYç9y™«’Ílrçe‚u˜ßsUñæÓ?d ½1Kd`@~Ú\UîCÉXÁ|Ý"/¦%.®ó$bûQ|4vR]50ÁD'õzùÎD±ãYYf“‚}³ìâ*Šª'i|É~œerrµHÀN£éÒ#6-u%¾•6ª®ôR4™ØÕÄç¦MH“áG 	\G^ë@v
¤	¯³Q”îNãI÷$J‹¸÷´*;fN&§ŠìÅÝ	,É`ö›Ðz& ÒË˜¬P ÄE<N\jüX•Pì,„è$\æ„”y4)D‰¥!ÈyáÃ'„+0¦aœFy U˜çŸžbv<N‚lÇ()¢ã4­]§Y4ˆÞ´8ÙBHqZöOùNÅP•‹¥ñÈ‡ãµ‹¥!R°œcð*\ÕóA6†Iy4³|ÕHÙ:ëÀÂ=Ê`£é°|ÏÙF
-EŸþñÓÿ€•îC¤j"kùÙ2òò4ÍÉd½önÔšöÛ³¨,6¦Ó×HtOã}N>2ƒIËdíºðÍôW]VÄjÕÁ‚Ù'ùäâ2ÙÓ8ñù•ÕÅ£íI™_­÷'Ù8fÿ÷¬Ó±3oÎò"ór15”]sˆ~6é‹Ñk×HÃ£èŸ$8IÝî˜pÜ/“iÆÖÖÖXç8*`Úzbô ŽqqêÑ¡ä„u­nõ2u‘ Š\ô30jjÞå©]®_Â¬‡x‘a;‹¬óþ8&;a2ý"¤é8+aC9IN×®õO{ “Ñ‹LŽ`‘qó–8góG×æXTÆÉµ‘çÑU?)ø_ÐuïáÊ,!ìžS€tç×n1Ì.Ð¬åçs/’1Ð¯ý–åµ“·z±t4ÓM(ûO‡±·Å–ƒx<Åí©ð0&¦(‘ßÙš?·¤0ŸdýS}Hßžz«‰~ Û=þëçU€°f½{,'À GY“É0â¢{ÜOF=öõ×l!™ S–Œ^@U;£¢É‹z~oÔÄìEW¸@gÜþ‰³¼t‘%£Ë ³bCÊkÀBöWæ½ŸÆ“ÓòìÈfG€ÇœåRËlÀÒÊ%'û>€: …a,Qê‡(Op,ºªéE–öÜÂ¸Â°r¥ÝX+Í‚Y6ë@Ð	vVÎê%ãäÚ·§¶{xDrä†sC«»“ôjíºÌgq`åoL’1ŒwxÿØ%²ŸJØ(Ää%¥Ž’$ ŽF¯‹SÍqÞX£w©ÂŽ›Ý#0“°ž×äZ¶*;È¢£üA‹DçQ’âê©\»>´æÈE—ñð)‡8™Gwª¹”Ÿßà¶=Êb¶—išÇçI|ñJ6÷5¶Ìö³Ù"'ëýz­ÚæÛ<4®›ãÜ ¼;5oŒÆÉ$)JÎIýCÖñ*m6š:ªÝ;‘¡i`2Û¾1Ò†Á…ûÄ=z?’^u‡P7ÑÐ›I|Á¶PNéõËìU6_÷a)LN»È^¼íôÚÁ¿ˆf£hYS°iÌÞ<ì¦Ÿþè ÿÈ ¡Vm=[.*Í Âjöôd6rÉéoñ6ždçØ— =®ÈáèMIlÇŸÓ<’Ï‰»)bšÞÂD1ItÄ¡B‹nL71àà<Ä!'´²½ëŽ¬àp]då:Œ¿˜‡Ð\‡oçy–wøª>Ï’ÑSÓ»{WÄùžxyèê€9ì†hW÷z¤~>¥•8GªO°kšÂ­«T«wÒÆd¬»tMöQú©Ù-T];»9<BØ’Vn‡(6¸3`jÒXj7~H"®Û€Ý.*®&CÖ•pÅËòä4[+	¦E¯©è"JJF[ÙÊ§¸ uGÇ‹ls÷Õ«íÍƒÝ7ûýýWÛûï7wßllìûl¥lug4P?aÇ7-¶8õÅÞè|Ôw—åÍdà¯JãÅyVëR¸*™ð“šQFV¿ 	©;aM6 d€_ $h³§]½ÞÍÞ+±¸ëkœ`ï?åÄèú03Àj<Z€õ®1\VsÃ†Q9<c]Àv>QFÀ9ÎÒ¸Ï×~÷[Þ†O,Êt{9óúÒÇFåR’M>ì„Æ£Ã¥µÅýS©p “fEŒŠëX*~qºp-ÃJ•`Ó©ÞÌª”x»¦yNOÈ‹˜Jõ:vZð=@n¦v¢¨p`F>ýÓp’ÅËÞ§)–NIÙ3.®îN³¼”Û”iÊØâèÆ•!„J°ŽŸU¢sØ×±š"g+âƒ@	b©Éà~%~[ 6|˜,PÄQ><;ˆóñ¢`ÉÔ«U¬Ó¡eÜ¾ä;/óB¿Ò2Ï8<z®ø:Õ"×Ì“òû$¡¦U9q¤àM©)É1€”Û4ï5¥ÔìÑžZIµeï»è*[š&„Ã‹.›|eXox€ ¨î|n”ž²6WÎ]qçõòøâÅ û[_	p;Y/þ7úÕ^þlœâ÷>ŽÝ\yÈW Çr]c.ñyB¤”)Y^fßÃ”e9SÌŸÈ˜É¿£jDn÷ýÈ ¾í"C,1û‚Ê/×;ÿcý² åTÛ"E>Ego$½| È1ˆ¦H­ãB¬F ßÂd~Î/^Äù&Œº«N¬Œ\lV´QÒe« [“U˜e-ÅUŒ>>ó‰ÈßŠN‡j–‘kl®w«B~ƒÚéÇ@-r…c5ÖòõLÕWsó9P_óz¨„$ˆºx‚03T’»¦ÚzU7fShO~ ªOìë¯.G§VõÇ®Ðé’ì“Ä4¥S±1J·FñÀM”Sè&«9qÓ„½JdWy*ïšµ’…í´ZÇBÙt’gã.ŠGûqÙK›ëaÄº&h×ëõØw»„ÐØ¶ØPå¡µ«/’M}1°§¹5ñAµïG”ê~)`8ŠÝ½ºV5Ý=Eâ^d@ª¢I³‹¦1‡cßçg<†Qšú6FžY¯ís‚	¡Œû(#BÚV|ÍRUŸªqˆímNO 6ÅÅõËbëÖk_j£ºË¿ÛZ&6E<Cé<uk:­NquJ¬®$ÅÖlš&C¡rà* %ºzUY–]Ýõ¯¿ÆÂ1 ½P©=³!ïÍl÷”—.u¿Uê»äÜUWq£ 5[€fªß
f:c?~ú#‹/áwÌ&ë‚Pœ@I´ãØ{¹¬ñÙlµÐÓ-OÅüuQ[&³ÞF{±±ØÛí7»?llnìZ"X¿ß?ñì0”Ý…±5¸³à£!UDéy¦›mÎ•|é.€á‚X’øB…JµS|á‚/[Àà£¡BO°|ÂÂi¾FzCq%^«+Eà”$ð©&LóžDAç¡FrT_úRÃà	ÀnM¢45ˆGP“ê„¥´fƒ“¸ðaH«“6Røb–~Ü‚ÒœdHrHˆŸ{@–h½`zÖ"ÃÜr4òpˆ:ž|lÎ/>lÅEücëvì$g_]‡«¿Q25ì1<¬AXôÅú5‚¿3@§‹˜Ï-WÀ Y±ìÄ=-±úÄ¢q8àºáÿõ>zzeÑÓ75ûÚŒ-ÇÙyë •ÕÔ`^@7¡ ­Û‘Ê› ®•Ùéi*
=ºÉˆhãÎâáÇŽå–k#üÜ£èí	è¤‡ÍÉèH/‘–A].x•œ#Žï
.r˜YªÝFšâ ïaP–fs+¤+CÓÓíöZr0|3&„„A‰—h{õ¦ÓBé8›¢qPkìçmñ³D‚|¢¹šKrÎðO”&€½ÐB×†œ¡$›åŒ;“ëP¬ŽC¨bdCÔb#±Õ®wzUèHŠ¿Ï+jÑïÜ1hOD·/qGÆ¥B '2àùr­Uø¯9Ž7œ³8¶tÏš·8ötÎÀç$ÊM^tºà*¤l¡R÷ca¤`,â2:h½NYŒï–ÇyØÍîkÎƒ©VŽ=Å…«kgö÷×”!9¦w€ì|ïï Å¶8%l{|2ÇlH|Ÿ‘õ %ÝP*	‘~£°3æhpm_ã´;âÊ«Ÿñ÷ú˜K ”B;c…BZìtŒ^Ï~}ðúÕ^ØN¸“ò¹‡h¨A‚âÚ~ß‹õþáÊ‘áB0Ñ0'"7üäJÑm~Î¦ÈŽÁ2d°W³hZû!âEž]ÈcØÃ>ÆWšÄÝ›Ž@‰ß@>(¼{ü#z^
ë±Îþ	Ûß‘oÁl®U’„šBP¥¬@1¹–JÝ¼Gmegß n;µÆºHÀU·	B4z¨Þø^‹fŠÐÜ!¥’ÅÊ6VÒ
]š0UO8S0Aä‡­#6
°îy”hºéôdÐ=²(oú’"0 R(Ò‡ÇòZCè©S7ÏoôO¡3Ám¡©½Pé2FLEoæ}ê¨ÚšÕŒÖÞ4µ1ÍŠpÓOÿRTÕîéƒžúó k5s„üÍ?{÷5eB6¦îí­0ôDæ©8ëO¢””Ù3‰5EÑæ7X|ßþPSZ÷’‚/ñµ&ûYrœãM=Ñ2ùÓŸDº©é×*©¦¶Qrš”VÇ·dÊð@ì1’;›´å^ÑaªjmhÈ)6V{«××$Õ-l­1RSšœâÖÉâ¨$Eªƒäåk±!7YáX¤Cxx±¿Ò5o«šëq›\7	£ŠºàµmCPRýáY”o”ÝœÎwÓ©ÞÈ¾å_‹4ÆÝÕ^æsFysª‚3Eky›9ÅG¨¾¤½‘ØóyÎEa-†,3fT´ÓéI4£›§Ñ•«Qì.V¥²šê”š×‚•ÐùZITasI_¸
.Ø4pÓØ*dð4ze«.Ág‡k“ælž©"Záçîàö0ƒ­ÈœØŽ¬F·T	QVn5([r˜&Þ°“æ‹^¿Q?OVýµg3ç<) J£ûBK	(ÜÚEý®›%®Ô€GM„ÈÊ'ÂúÉ|tZößRÈ†Ø‚(ArcH•Í¨áè}›‡íËahÕ‚	‰úÝsé°·T@ñ4Î÷€¬D¬@UÝžŸa\ÿ)XoK0'Í°Ç|Šâòß¢!Eâ1Ð[sÔÑ¼r¤XàAZàœÈÌ—•øÕˆimÎu¤X­ßÒ¸”¢jŒ–÷+O­/ÅÇö>çƒÔsO (´9=A1S›öªòÁ&ääÓ‰Êõ|(ˆòÝ³lùi?µ@(„C~bh}è’“Is>,Ou©À"¢äwLæÀ%Þ-c°[¥9¼lî›u¶i—¯é%‚—ôR— p–¬­† ¿³!ûí
ý·?˜äóÖh¡ò­ªœ5bSXgpj¸ýí·–>ÀÖˆ‹G"»“óÿKé9I¶_]«–èyK¢èFaY†â9”\YÏÙ
[Çâ2á†%§@/x(ËFüèšoßýüÿæƒYË·ÔËÊnAíØNV¶B©¶1mÎŠ2K{ë;Ø6h¬4–i}nm&é©}äwê¿ýõÆÁþÆÞÞû×ÛûûßoÛVÍxad o½ÏµŽ‘žNsƒ8·Óî6ù®-êŠkåÓå_Çœ±sÏÏè#û0Þû5øé"U—kQlkfx…¸Å;V&=@/BVÏ*Ê`‘#X÷uæ-ÇœÌHLÕjfuå x|MñPnghO‚¦ýkÞ¥ï®]ÕíÃ þi qú(ÛP'åÏñœÜ ²£ X¨:*Ç§ówÚf¬ =)Ôê3yVäçä9m›ÜÓh”ãõl¼í0†™+Šd¼nóJ†~Y$˜®t51â¯Ô‘˜nU¦óò»4LÜ¾Z„Õ(èïg1Ýˆ’E0þˆMpœd‰Ø(ê³x‰Ó(&e’óbçÑiãÉ#–Dùé_.rè˜:»‰nhsš?%â²º8+’ó¨5býtÁže?Æ²89 ðäVe<YEKlÚŠþ‰úh]Ð? `×V ^¢güRHNÃHlAW~¤yÂ‰qŠ€œ˜7«û¡²-è¬¤´·árí­Ì'™U9O›¬½MÏqXl¶V^SX•W32J7ÒÙ„[:ÚG›bq?Õy%ÞrRºbL©/õü"ìÝº'Qö–TO»µdæ·¬[]'Å4ÆKWK¿Ò~K‚^Pðô*ÁÆ£ÿgÚ5Êq\^ÄñÄö41Ž.—.ÐAÅør)Âct=ñ˜xGyvöˆ6#<9¥aON»²Â¸_ÑÝIv‘GSËÓ
W¿úô§ßÏ ELËgH‹•#Ãêôpˆ«Œ‡V!G!Ž‡–à~ÌÙ ÛuduºÔ*ÒÑÒéèH½£óã3„8ýð{À\B6í-DÕ‚¾VˆoØnm÷#lzåÖñÁ±$‘ ¯]¯þêÆuæõž<ß‘+J/ÛgË</àö£ m¶ø: *`€>º@ëš8WW¦—Ga"-SîÊÛ“¤§f”ƒ†ßÏ¢<VSñØ™Š |}¯i§ÊE–è´ö1s{4ãU´Á1¡6Î—¦™Pý;£|7åžš0MŠE>‚U¸>|ðdßup‡ñ´\ëô/Óâr‘á7‹ñÉF-\Ÿ6¾gÉh;®œœiòœÉµXÂÈ¦ÛWWV\—K·ŸXâ}íöÔc+»˜´™W1ÂÐ¼úˆmyý±½}¹$þ8†ÿàæUÀè`ÿ2¯ýMÉ)¯ÜÈ±éÒw€ŒÛ%€BÈeÎƒ½o:›‹{OñÛÞoœÎø+Êqv8›rövB˜±áG8–.ìÜøØÙÊ;@ŽÄqç´Àí¸a
öâ‘Þ©ÓH¹aýø•çíš0'7Õ-¹¯w	ºý}¶¹ ;÷<³¡y¹{™	Õ‹¿ñçB³†Ÿq&²ièçÙæ¼óÀe°ûÙ“À\Pþ3NGžw˜'`'ç1Ã}â$…ä¦Wè¸ÈÒte¯r‰{äý F„¸ {ÞfÝú`L8u9‰vÂ›Ÿ?û>šÚ­ÜÖµEÞ1l’)ÕÏ–À7`+7·êÅeAZÆ-Ã e\<å¾ŒRÚ¯;ÌsäçvÑùÌ ËÝ®Õée*¥öØ7pM7^&—ñ¨»êû“õFÉØ_	EJ„'ÆQ=êVQ=ÓàŠ®?	`/—9eaÀÌÇ.åÊÎ‘rI³ðxLOA-¨P‰ÞñÐÝ­ðŠßo7!EÛnéæÆ#gÐñ8_“þ”£ÁºÛ—Ú5öpåáãþÃžËyW™‘N•õEHuìâI£3eëâ›u=œE;‘=—Ç5‚€ëæ¸“cáÉ™!?yÑN©ßã£ìò½5s˜MßUheL Ð„ù>A[ø¾n˜°æÉ
ù¦þóMXÀ+zèk3±ÛÏ€:„½û,¾WÜt¥1„ãö2åÞ¼tíÙóÜðáós›Ñ{ò=®K´âkœûáôä¾·+3	]pçñg7i-‰à¿ýw<q#ÖTw ˆMQ*îHë£Lüì&èó®*m9yûù­Ž~w·‰­Š^÷³›Ñê0.(¥©ï}CR"`|ùðô‡;gœÍ9cl†ãkVGpðãj†#:Ì¿´}µÍ¢¦–Â·_×µÚî†5Ö¾|llA¯EFq‰àv"!?eºOyPÞvøù
ƒÁøu±-ãZøc#çÍVÈ
¢Š¦á-Œfàñ¨"îž55ªðTg5*6´5Ô§ÿÛ²w•i£T'Åê$­#šïü¨Z½ê6€º'ÿ¨éŠÚoÀoKËëÚsølÓœz*‡:×e;È£ã(=ƒiè*‹žjGEUo¶áÛiTkýíB8y«# Zubk	¸ZfÓ¥Õå‡l‰c*êO°íüEž€~ç.¦¶H]<‹z¾˜C .š&£j±¿n€ÓtéoR´‰šNT'º^¥Z9“«†x],=þU¥¸j¼26o¬¶#VWül uhoz=KËd?Ä
ö¦X»&ŽøÜ”ÿî=²gÕ;’åÖÍfk24ƒÿ^¸nòñrù
mêóy§ï¡¡Ú1‹}>ÄpÇ¤8Qê±²io÷ÜÝÖc…·úìàeç Í†Q(G"•±Êæâºçâ¹CwU/\n»‚×þYÌ;q&ÚfÖ‰³âûšsáÔ²aÆE&1ßÃ6ó=Ôó=Ï÷ð/s¾mg­m¦Üv3}_³®6L¼Î'æ¾h3÷…žû"<÷ø sOÜ·šy’ÿ^æ]TXê[‡½c`Ð;…½×` ¾0 !´žÏHFSÞ‰>ä-QÂÈ´»‘ëw¥‹ò,ŽFxÊ¼…ò%[A‹«LPBÁDË3gé~‡K÷1°Ô«m«©ÿåÙry6gÁXÉq¹¹Äãì2›[:I\2×'u'º`áÞÐ5O0wÈ6ŸvQ˜]Ÿ†Ò(×¡z‚¯ç™X— ¹Í[Ç=oEõæÂ”p`QÿˆŸ
—§Ü¬éë¯ƒúè*•zëhã±6<§ÌÓYhÛ/³…Æ
w¶·²0&‡õáL;Q¤~iÃãªŒBËã—ú‰ÐÓñ“ú³<½38«Ã8®°˜Ç…®¾TP	]Ä¢UÔ‡>däF‚b,ÒÓªÈµóÍÊ³Yi]—`Ûc†C‹îcnBKÒrwë
lÏÊãltEáÛÐû¥+&T‡“¾¸ÓŒ…k× wYÅ‚–~Hd&Rå·µ!x±s/àÉÊò÷f@»ÂÏÊQ˜ªP+Ó Jñ±Ù<ƒ¤ ÃaÀ¾e«á#ªÒÛ¶ëzTÑHÍvØnC$[beÈNíM·jÕÕîTºø"kµa·¬ûXÝ•ÂŠ2L\±ŠµS3ÓG"wØêLÑ¿ITÓ	ËŒVótÍ]KµìC|·w‚V¼^gˆ³“Š£nôò¦›³0Ím êæ]¨I3X*vL«3æŽÕªkrt… ´_é?	mcÓô†^þ´°Pž‡ïŠé,Ÿ¦ÀÐynÙÑŸ•ã§y© ¾ g_Å«Ú²‰
Y2ß¦Ud¸ÂÌF<R#1’Km·žÊið]Ó+^ÅQØTÔÐÌq^'ÕÈÜQH¹JyK_ü¶ÔWRßÅÕÃ¬øP0‰+ûZ#T-Ÿò>Õ\Öœ«=ªHjnÒÜÒ¥ú\ÕSs{ÖåsçfÜ\­tVÍ­ë+N–´7W»T½Uß h’\rs. Õ4[fGMÖ¦yIouóò½®ù
YÉ…ÜVZQÁ¼ŠÐŠjæSˆVTRŒV‚ÜÏ\¹×ÌÕ‰Ï¨P5=¨osîz5liÕ†4Z¢J{èK¹ê†ÜÛPíFUö›¶jßþÉ½ŒëIµã Í«ìhå%Â*ÁY(–»Ž£ªÓŒÌ9‹Á Ùš)°8!tÂö×ÂfˆØjýuk5TññÊÑBµ :9¬ gwìhyÆ‚üÄ8¯Ò·o«£AÏ9Ëü¶Ìî¬<ÍÐÆ­õ,KZð§ØDÚiVeÕ³íe¤U¶Sê£BÝ!¦ì]ƒJ
ŸJ`äQqöÐ˜jUÁµ\aÂé«C†Ñ×Á#[6(·=ókÉ¾3>Ã,ÝX»~ž‹ a·O•\©]þ'Ã”Ã€{OÎfc6)ž`tx—=+ø!úåŒx<Hô}y7»'ä\÷jŸ$òÀv¶Š\*j+·]6)pGQz=±¿P¯¤›)`,Ñ´[ûðxh²§q4RŽéz“HáiØÎÌQ¼Ü\õÊ®où„B™ÂÒ¡c±v]å2±…§Ä…‹€ f\„£=Xt=áJ‡‰„J5IïòÔ.g"I1lg‘uÞ§ÑäcÇÚý‰?YóSŸ´¬]ëŸö &£™Á"zi+£a‰³7ÿptmîz¯Œ“K„ËM
þW tÇ{¸rÄøÃ-@:‹3m·Bƒr‰§	XËó/7özÝ’ñ§*—Mg¶¢dû-Ùf?îÞoâñIkQ2ªTßuPd2Ë¤0Ÿný“~Hß­°K¢b5å¯ t»Ç?VŠ·° òä‚‡5´|‰úí©IØ‹®¸w¨5¯âd+Åx—þß†z@T£;„ì¯Ì»ÜDlþ^:Et…
s99­\^²ï&ƒdHôù!ÊÜGŠ®jz‘¥ÞEfqW=¬ªkUY0Ë&çMp`gå¬^N®š`¢Ù;Éòa­îNÒ«µk”«|c’Œa¼2òÝI%lêqŸˆ”ÊåŸ¸>o¬Ñ» Êå1-…kwÍ[·VµÜ-èÚµüAGçQ’âdêI]»>´fËEœñÕ€u„×WOãÂ]¾˜ô„‘1îÅË…Ž·“ø‚›Ž0ZPŽ2B6ûƒSáÆ~½Vó}Z×í©X,NÍ£q2áòˆ¸ýâU›ŒPR=¼wNœæe6¶‰rA”6.ÜØó~(d©êáý­†Þ`¬ÈË˜PC“ðUF{èLË¥o;½vð/¢Ù±ŒNÁ>¦ÉP. Ð²ü#ƒ…Ë†®/Í¥ÂÂ½yðàd6áþ}ÑAÑÐwÏpM±v‰áøsšg<Ê!üt·?LÓ[”(&IŽx!4T“ i¶1ÌøŽtx´øàfÀdÃì	g!9í•°îØÄ.×ÅlˆÎ|;ìïµó]\èçYÂÿÉ.Ø»"Î÷ÄËÓ@ÿÌá6D»zHöBý|JG=*ãÔô	¶JÔØ°FëV42Õ;.)¡u—®É–"J?5ˆJ@ª¡kg7Gô»MZq€™7IJ”áPo©ƒ‚«K1‹ö
¼Ûœ¯,3œž{Z^dS½Õ”°.f,z7/êÚ2¶ú‹Ží~]{âh¶GSjJÂ@HÉ×4¥¦$à2)õ½z«)‘zgZû•~·J™YŒG	º‰W¡šãr›$X1ÜÕÚ‚53™¥éó.þK«’× ‰Gýú¶ïEž‚kv|+p‰7«lggÇY”ø¢Oa3Š:ÏÅÚ!ßHæQV-m@;#Ñ¿-’`5°—²ƒÏ4*ž5Ü³ìB/½#ö’ƒP£sM™-9Ý4©=Ô¯^fùo%QóÀO?É6Ø ÛÁI™ÆÃä$’ðPþu<ÎºTÁ.c—¸Ê½¨FD‚&x¬?‘†GZyYü6)Ïºøé½‰ô×/²¼ìv£Evì0ö(G*´÷+&¨âÒêS«øq øquqRZ¦ˆ¶ú)g6³ñ4ÊcY«qW/b®,²CLG=/H…±N¤p•ŽôŠ\…DŠ¨
ñÁ	SþU…	)CíV‘Aý~co]‡°óVÕœ„#HF‹ÀiÍÖm´‰»qÏý¸>ÚkÂG¢c¤ý¤Îz!ènAÔÛS§Æ{üÔ¥_TÆ‚`e²4Ž&ö(»>CÅY¿ß÷|2Rãub-*p­è€ÐT<Ø³™³ºÑm¤<^ö=JéÊú	màÌNû¤#Ós.ûl/^ç Ê¬`ÉÊßYžðp7^´ÚÛ„=Úßxµ½ÿ~s÷ÍÁÆæC¶º`“?ÑÄSÊõÅV16T}÷õÒÓ…ÊÀ_uV¤¤Ö®æ‡áÉ„; Q™V€äÎ±“¼ó2µÆÔ‰²h‰yc…béµWŸÝU†aÌìðÔc“ö1b1¢SbòT¨D3]*…;ZS/Úe‘L\z,YBáNu]b¢Õ«q%¥R,4*Ñ‰’©’=cº“*Œ¨J@áØ~CLï7tç„m_e/ÐWè0ËGÏ-”L€O²+ «uÞ~oÁˆ´åï£dšfcìÒ–ø%Óã	®ÖÎö›í×2åæPvˆýû5üî«1¤Ñ$ÛžÉ¿ìá›j‹Ÿ[ñ9@ÄÈU‰!ð=Øâ&þC##CKŸ*Ö‹D˜À©¨/Zq•/“‰Šøâ|Aqf÷£,kÇ®´Q¯ÆÓ¾ÌÎ™TëÑ°…ö×ŽqsÇ¾s7¬´“y÷7½@ï1œ6L@„Ë’é:Í;äÆ<PÈ·\Ã«¸áØP=hé]8àW=¿¬ÈÒJí+Û^4M/ÒÎ-º­ß(† kñx|>_\q©—ïÜÕ{šg³)W	r…‘@å£. ã8rµ¦éYÕ¶¢èãÁ§N8Žê¤ÎÞ§)–N	Ð¥B™ãB–oGÃ3µCÚÐ¦ˆ0Ê·'ê”¦Ð0fb‡ àv¯äõ˜ùðíšâ©1— ß=þö»~,·]Q¢'öíÃI[tg6)ìèÛü‹î.|W/xa*C=ŠAE½d4‚ð2€æS%†H¨õzs½/õîiªwC¦SÙÒ‘¤ÓÈÂèÆˆ$àhÎ¶Ó]ð§?) lÿº›0pó›Q²çšë4³ýÉ«Õ€ÉµPX¯û8 Ö¼ü/ªð¿ø÷ÿ„ß®WíÇAÁåeÀÜi™:ù`u8Ko?ML¤]¨ãO\P%$§ƒTìT¿àd9BAWÎ4†6#OB¡ÊI'rnº?F¸ˆóM´|2víæxÔ(fí¬šµšáQ”Ù‚ÖÌŠ‘Áëº©QW!5²X¥®U)º¿&€d>‡»ÃC@ˆ×¦üƒ=BÒcSª¤Ž—¶k)‚í–å§õªÆ­¢^óVûIìÔç!—jäÓ[ŽûµÊÂÛ¢”ÈÒfWµ×óëÁ©z¸d\Q™&ƒÝºÈúY0£á8e¯ªNàƒGbë:T»?Twr®m¦M?È¦Ñ¾URÈA°‘à„OûðÄ¨I™©ë{œE… ºr¦¢èj!©'£“C*'¶]^­{È…×•¨sAp`Ó]ó&îA$ãì$²¶ ~…+äº,’R’K„¶ù©Š\òsâ(¡/¶UÍˆÿ† F ©¿Ý¿qT|•–õÁš’9åñ•Ìi=ê¢‚1M²§T‹æÕÚˆ…:£¢úB˜ýß®“;0ÍµBª¶@8d~Ž DÈÉˆjÕ8F$Æâ„o½ÂØÞ	,ƒ”ÆRÔã.U¥!°‹ê=cúÒU%îŠ¡ñ-PŒBeÚ´Ùt5k’¡}Óê@÷+ oÚRÙ0ùQšü!Ý.È¬*ž›–›£ËŠáH¬Õr†œb^‚Ì3‡¡ˆ|úøøïÕ4ëCä*Ud{àIì˜æB°“_€¨ÒXÎ÷FSg3©	º rÞ2qôÍÎiJÇ9Dö36FËò„¤Ó«:¹å1‡½Žã£Ž.úäüàN'íO$Nùá­cRš{¾Šu‡'üÊ=-¼Ø-URFäHfw“½Ô…ØÐª6:•[Vï¥%ŽÈÏ*Oô!šNÓ«·Âû‰=é¢{ OôVQmøwY.
Z'o´Ð!ªs#; ²ðÙG3ôM+0œ«PIÿ,T€´šõ¿×r¡ìšÅ5ÁÛþúku-ÇVóöœ}c\œrÕcÀ¨7‘àyñûÕŽµ—ð:(:«3Yw’DÎ>;î¯,ôaoãíÆ‹OÿñÍ¾ÏÎþçûÏÿ‰mœfyÄÎ³á§fŸþ‰EhœÇ¶1<û0É ËùÏ¨Îðé?òó†ÓhL[~:KÏ`}±ñ,)#Xë2”»ˆj…Aíù¡ÉÃr“aÊcrñ¸î €âÄ'“d˜DÐÀÿû_¡×üÏÿö_ÿ/¶1É€Ò`>BC‹8ÿôG–ˆÐ·ÀEbUe6Â8h˜óÇ,ŸÀÌb0OÕí>7x3u„½ßòîñŒñZRß9Œg•üØ7:Ž’ËlðàÁ>ä‰—ÆQ’")Ê7E\ÑDªüJEOp°¹ãœaÁÉBx d'H€øÙŒˆÙíåâŽ‡¬}ÀøÉsRèüÐ•O:MJq~Š}ÝÜ{É¾eÿþT®%$øWæàW! ºOÿZpXaÎ">MFÁŒÉDe|ð`C˜y$0CÐéaœB2Ô×	C#Àƒ{1dç—='1Ð…³²œƒåå"‰Èøñ>/¿ÊN³É½ÓiYÓO¸fæZ)2ó4@d_Q)‹€žc ?â¯ƒ„‰Oÿ<ˆ!N@ÁìãÛƒ™=þôO“báƒÚ‰mÛ U™¾õa·T”ÊPtÈí@Åiz…c‚­3¾„lÂè„ËÃz÷ét¬3‚Ye_§•@TŒe“½
µ‘ç†êfÌšù ×Ù-°\ »Ñ×…*N,ÈŒÇãu´ÆÈzas$Ž¦¥$A€ì€õÒF	[ŸÄÈAÇèýÞ™\ xâLêøÊòXÓg;(¥£åPT…	.¶	6z’%à.8>¤È¼`{x¸òéŸ'@ñØˆ/ûÓ®¨ÂâË¿º¦ù1K&]dWzÐ	 ¾'¸¦1+/À#\¬œ1D`±")å‰Cêqž7À‰Ï)üƒÈŽNfúVBqy4Å	¶º"§[}§qæ‚[!î‘rÎ\Nî®éOò·0Ë¿›ünòæßþ•(#fÒøP~§ê«óHÄi™‚'Õnlnïl³­]†¶o7v°¤Ùç€Zé@iržp(M#LŽÔ_@9x{ÃêV¡ÿ{ûû»¨xã-Ûe{»o6^ñ&6ÞlílA†~õåœ¾Ø’(5†hz59‹—`Æ–ôÆÃ[zøoÿ9éÝÿõÝ6Ûß~Ç7	üõæ×ÀboìïÂï¿Û`l2þ°ý,êÜÛûðïæ{½yE‰>¯òVùj‡çy­áÁ¶·Þmnl»ƒà_ö·¿ÃÀŸ|0Êmž}çÍ»·öÔ(½‚ ûÓ ˆ"}Ôµ(	%Æ#o´±@SísÀÂÆ}4!‡´­ø$š¥e×ff‡(ö	1ùÆÖ­×¾d_»Ë¿ÛZ>…õÕá 6aÅšT°AZ²KTbu%)´¥T&p•"Çîit2âZzjÿºŽ‰DqÓíêáÁzã:pN´UjªW!ûÍn‡—×>°t%ê{¯§w ÂëñøÒªnÖ\8c?Ý†3’¦*Ò­|>'¥h»¬›ìÓ)Ÿiû;{Û¶pÌ÷R'¾VÑfƒÛ[0ÊÂÃSÜèÜzêUFÂ|ÐšzžüÛB¿@+èe™ÃŠX’¢ÞzS"û
•1'Òócô¶‘³-Ó±öö[0°vãÐZ®"§_è¦xm]Ñ¦<¯Žu×¥ÁU#”<¦ ¢˜@VyÃeÝG€v'ðIcE[™¢ò÷ßGÓÝQxüÊ¾Û4Væ‹3`„ºÐÈa¬­ÉÛ9²/·‹‰ê‰À‰Ó¸DŽ¥+{h•h³67^m¿ÙÚx»³û~csw{ßî‹sê8Ž8+^Æ	GÙ—>º, Ý¦KUF=²a;¸Àù'Î³¡0—æ…Îr»™|_üd3iªÅDŠŽø	é÷0‘¤+ÍóM~Žy´o¤8÷CK'æ^‰üÿk[.òi÷¬y'©#>a+FbÏZcÂÈ+´Íñ	.âSa¼hš	0ò>ºFŒ,CF•bŒÅdI½äüJïã–å5·­R³¦ÈþO§1¬ßD›js¹5îEïö‹m€í}ö‘‡^ÉqnÞààaÔô™5ì•,¥.ðt{O|À55æÍ¦yhe€YÊžMäÑâ¥êzŠ¬6BbÑ×›+Zà…Qà±IªLìöú@Qpßí"‹½b3Y£cü‚7íƒÕ·®N
²¾%è£9Á| q_ÝÑÇ{xMCÝUJEÒèDj­_ú È1´Ï)~ç©[¦F¥^fí”p%ò*|8»Ì'5ÉA•½ƒÂô!©«»×³Lƒd-ÔzâÆ®û++C¬"••Zh¬‘TÉ3Ðˆ‡}`¤JÓŒ¯gFgŠâèžº™¡Ó=Ó{“Y÷Þ?ä‘€Æ
xçpÇQw<’$üõDL\½¬¦öÙ#Nâ«û*9Å"Ø°Ì¦+DšÑW~¶µ¯ ‚}u­ûNoüŒ£‰n™œÂË4+Šä<NÇ\é%/òk@n¯}Z¹}‰»ŽC"	(‘TÜ>Ñûâ¾+žZ×0ô¾xê]¿ qp ÄZmª¶Gm¥¥­~QYD÷ÅoÉÛ.m©`Sl—Ò6K¥îkãÿSã.Ù*÷šî©§4ð­¯ƒ¼? Pû,ï–µóÚ%öÔæª­¶œ–Íž|öIDrrYJ¯ÏhÚŠ&2$e nÅè®ma®éS\’Úøq'=Å´˜È_]ó/7¨/ìZfD’ûXïósQi‚k™¶Þ|0üé€Ñ»Z¡åQë Û¾ÆiwÄï´t ýß#lâq2ÌªVÓÎX­&­Þî€¹‚ëÙ¯^¿ÚAŸúÛ)W¡?÷ÖŠº¸¯(¯Áø^ÀÐVŽŒ–~!ŠHç¿Ì³±è4÷} Tm8k‹·¥}þ¿ÑÍ³yÝ8´ÀRGÄ‡Gîz Äo Ÿc·©–`AvgøŽ{3fs}BI8 Ÿ;¨ª”•[Çi>ò}´­9úBÝvjo'WÝ&ì“Ðè¡z÷¬ Õé8ÍC«£Vd^]šˆ+ZÃ¤}Ìç5Nx©Eß0—Kõm„RtãaIL(¯b‘¯|ÌŽè>6?!µÏð¥/?¼ÇÓ¯NÏ×²Øž«%_ã¤Qhû2h4©dÖ@ìhˆg©8ý<ÙÇÆ,WèP¸!RK/“7¬ž&¯dÚ*Ü+	9QÎ‰]n–jÌ¢ÀÜ“Ð´”‘Á:øµ/Ö¦_Km×fÕª¸ƒVÛ76£J†/?5µ¬eßàXäÖÉŒP[{.ÒP‡gª¯ÇÜV¥xÎö©ßµZòxfƒ¯=òZéP³Ž´ß¦aŸyD«LHÔïž»>ði×¹Z£¶‡^;¼Ë~ëWÈã7Ê•Õ}Ÿc´ö¤ÍHn#½õóÓŸð÷Íz{¯®¯®µYìÞPŽú¯ª|eãÊsÀNŸJèÉþ^}6ÑöÌÁòu§•øpÑŸ³l1j×WžZ_ŠÉtê~›èÚƒB¶‰n·v>[ƒÔ¥})K8âk\¥ž‚«K,8PÕ‰õ¡«OBµYµ:Ç4B¾OYèð\}Gˆ£€NqEL SD)ÓÔ3ë„ÔQ+T÷±Rb1œa×ÐC
Õk—ñïØ-äúÝnpèZÀ¬R¯ØåÌ°­QÖ¨[d—¿ýÖâƒ]Å>¹œü_Þ¡3—UKT"GY±€^`äê7?è„–œN2¡UüTÓÓÿÀ,9ñvfÈ²+¹°5¬1B&¤ä!Å@ÝXÂaûÕÒw:´Àõò7ì :fo¢óäT˜}³¬ÀÖB‹ÇDWïgÎ¦ÄÇûÃË”gÐñt
‹Œa7.–N)Ö÷™îÇYÔÞ±ºÄë•åÆ²&ÒMÅ 2å¹ûaÿ‰¬½ßø¶«t›–k?^B&0ýsÖýº‰/óŠ>"`(a–žª_<ÓC?ô€uœ¹^°A[è2²y¿ˆòÍ³(/)î¿r¸gø[j(®C|ß«ûœ“(™}™(úöåNÞ«¤(ëçspûOõÂ¸³g{n¿®ÄgÛ±~3¡	å:Í“Ã0¢a´£ÌëC–ž’×ÇÁh¹ÏðúÌ&tÈ¯!qÀý^pÅÄËd‚‹IîM'	¥Ž”ÑÅ…ëç?aí]izá½ sY¾Ö9®
Õ¾<W‡µEÛjÓPo…#Žp‡ùÙåf’Óøau¿U¬•;v»üÎ†Ò•½ÚÎ×!ÝO³¡72Óï¡ïÚëƒè2BEçìÆŸ÷ÙöpróWÂ=?ÈÅØÞM«»oÖôß^Ž<¥iY«æ!_5ß¹«Æ©ƒlàßYxÕ¶­7v/FÑ³³G~hcŒKŒCú+¨k|\;éÙWf¢Œ¤Œ`Å!ÙB6/9ž%ÂìÙºËLž;ªå³GÞH+hÞ£@§¯-/(B[T–5ó(ÃE]YÜ„š©
XdÚ~œerrµt—q<±£ùñ8©An©ðUÅî?©‰Æë¬üZË¸OçƒÛÀÿVÐL_Ò§ ¬>šÂÝŒ’ÂÇèì
hCf(Ó|•÷,ªŽÈóÕB.Í«ZT\ ÚZj¡VIB´øY…7·lèB›Ð¸×H‘g“òæºÃ:ÕC¨kJGá Ö²>Øj÷w-åBææ¯ª"p6½6¦Tu¬Ugi_pLgVlLw0d+OR ÖgÉ°´z‘Cå•Ãi½;g¢U«µ·ýÜq]ÞÃª¼5y÷Y³‹ò
—ëkv‘ŒÊ³WJXXù¡:ú^e`®Ê ¾Á~®@FŸuù™3ÂÜÑxXÝûá?Pw$­~"–C:Ù<Ç´Ï1ý9ðçªŸŸa“™~æMfú—¾É¨]„Õµ;Ê<´rúÓÊÊëµwS¥žÚ*G5S§	.TJ]Áñì¡‡áH®«hlç9ÞßÒbUDía½(Ê{T·*¦f‹°·µ6úNÆ€½>}|Û}ú„íøéãÙôÓ§É¾ßêHƒ­¿Õ¨o÷OŸÊ; ô©¹àw«ân€5ÖÐ=ó8·ìÇ¹QŽ8°¼mþ#¤Æ^g€ªdªH®‰Ôl”·¼6kS¨öŠá ß±—Î
Én<\	WšÞMyí,Sþªè«Ï¸-d*OœÀ÷w…Ëª_;ÏÑ4_šfI€þðþ¾›òèwZo
‘y€Vµ>KÐ~2€[åÕiQ’z^Nñ‰†ÃxZ®uú—iq¹ÈðO(Ð$n®¹vMí9CÛÝùÄêeòÆøl™ÏÛÜ2x«ÅïÔ()Ð=ÏhíZÆÄ©[G(væFŽFTP}dP&)¯ø¡ó¯ÛÈ©Pµ×27Þ5WÕG’Y#©LÃUémÚ!;Ô‘gÛWñîÉ‰…ÐL¶Ò|pzü£@<I&i2‰ƒ\U¸W	Æ`a/yX`ÔrniC~‘äê\~6KNÍGJÚ!Ÿ¸&ÐD˜»é¨oO…D[¡dy+»˜´%DbÄóQæ*ž°†#âôã9â½c„ñˆ#<²O¾ŸÅ…¨)·ç<ˆÆù7Xí÷ûU§BÚG¤‹†’vcZåîjw^‘·tíðÜuÈAk&‰ÈAN‘³Y‰Kä¸	j†³b€6rP!yiwØ­Í½—ÕÀÒ4ÛÀJ¥û™‚JÄÑ	ÂrÚV¬½Ÿ	@<Š‘M¹­Ž€A§ó\êÙ²øÐŸ
ÏÉKËâ*¢Bç¹úÕ² vá¹›®È&Ç€¹Ww§]½†Œ‹ÙV«Èdÿ™ ÍÜ$gOšWÃÌòÂÛj¹Ñ?S¸ÕÑËq€X4& i¤?ŽÝJKzàß |î%µ¬ªÖG¹Ï–Õe÷¸³v´M7=W¿Z$DÏÍï¹a~j‡ØmpSÇiý÷‚—Ú(©×r6ðZêóÍlÌ˜„ï½–%ùõÕçûqsÑÐ,ÎÁÜ+>jÅØ×«æÝFtîË%ô0éë_K”Èç|2Óø¤ilÊ³8uæe”úžXBß%®®L/ˆ†`6Ee>žò@7üˆˆr‘Œ‚j#Ùs¹Åècv±´:ò“¥ª´Dâº"zñ8»¬>‹Á×Â*eñÔÄ4¥7çe²sÁ~ùŸ³•ÊÕçZpâRR¡ÂOÎ}¢RžÍ7_°B•³­[æN;—™fšç¯B]OW\ëü5˜Û²ó—®8µvróT„}å×¬Ó"¯ó8º¸·£˜w†Ä-"¾£ç±Riƒ”.çÊ¯ÊÚêÎR•#wª·z¬Z-õTâut³r=äŸögyzoà®>è2rþ#z·{üca‡9t<J†wpÚW+[oš<¸qû7®P†}£]ú©zÊ!Uô1:;í‡–›*˜œ•„Ÿ›^$²ÉkXûÀ8¼ÈÊ®‚HC¡ú`ÌÁ~Ì³(õ±Oå¢Db´ŠúØ‡ä¨^ó'éi•eèíó3 R¶>æzõí1C°¹;)r»%]E‘!=°7ËüÍ³ò8]Q¸·ìÉÒ“?4›Öí{Þrb;"LC€Ÿª)7íQÞ”ª°€>¸×Q–Ÿ¸Zóð,VrQå¨b'¬ž½zÆ«=ëE˜¯Jj¦=MÕ-—ª]ž”OÒÕ/2]ª[¯•ß*­rƒ¬6ÿv‹9Ùgà?xPkÇägDþ¶÷ÍCÝ¸×5Wkì²H³EvÝNO¾ˆÞp‹Œrïö;÷Ví]úWc ö%£˜uŽ7ŽGÉlLáù7­g—{ñ¿Ûü6^ž­¶rj3J)ÛF†5éñÉC“º¶£©O“«anï4Œýÿçÿãô¡~LíFÕ°tj–>áÍ°©…ŒC<oÖ"hPÑ£»Î~”¾òq‘GSyE}ÁëÒáÃf-Ð®+½ÍÉèXŽg¹¦Im”èðáÜüÓ„¼¶ô×¸:tÈÃ¦E‰æPZäE´È¶°àG/´=ì5×RÇáÓ²9.’áÓáÒ ÜŠ¹F.•ë¬Ãö·ZÄÓ‹ ]·nÃhÛ•ðoOz„ETÐ¾¦ù¶Yu¬áð‘¾ˆO½ÜÆ»ñ¥ÐŸàé}äIŒt§d›KÚhÐöpo?R¼ù›ô£[:ÎmüÇ>ö©W?pß×´=º¸iÙ:Ý0âs´Çýîõ¼
©³áðˆJÄ4«¾ûPª4ßcU¤g•ªPš>èéYÃÒmŠ„Xõ·Æéa›–¼Ç¶®Æwà>w§™ƒPÃµÎD˜¸Ñ=Ò<]cé`‡È9rë„ëÝu”¾ý"®Tê
Äëw·¿k\+PÙÇ­‚Ì4¶×Ô°>¨¸—¿VH˜»;sZ0Ðgk†;vrc»©áý>ÿž\gó[·_ßï‹£„¿z™å¿•A»!¿jò;…¨!Ëën²˜çvZ|¡Ñ5iciö•æ„èñ§ÄÂºZ—l²cLí]ú¨£'ÒËîôÓ?~ú1ƒ­bî~Jð]Ð$›äå"®j¯Y'ÖÄ”Þ?jY7ÖZ¢SÃå5óˆó+£^¹»ôsÔæøFlUš_}3ž[•Ñ7â,å/Û|EŽ×¿,×¸ÑQÅIuŒ€ÊÁŠ+wD§Ø®œq(,Š†#T=ÖM>É(TE¨zœ‹~¢–š˜Uw0¬k‡ê² ­slUVÄñwûRŸÈ”Ûµ)yÓ†æ7^]$õÍMð>¿;ã]Ê³lÛ^¬Ö„	T”ß’Tcá‡íˆõO@|…ÁŠ0Vù>š¶;Z®8ÐÖÖ,´yê]¡-ìYn	îƒ<*Îî	ÞÕ[ø¼J_s°SãauªõåÏÂõ‹O®›7ó³tö÷µë'Õó`3W
ÞHò<ŽS@~@©ªù¨¯ˆ¤ÝÎÊ8‘ýûvè*7Gð/Ÿq“ÎùïžmL?ã=ØâÉÐ©à:1ô-4“žÒ>¹ŒGÜOp¹´Âþ€ëÄç7•£ùŠ—Ü8‹†Ñ:áþŽòlŠt-¹ˆfÇ®¶~ØE2µ¥è/BÞ8°•EV£¶â•þß>	SâH@Â*·ªË­†Å—I9wK-Íá—4ËçxÐµöj¼8Ó„nz¤…ñ±oj<¯7	ÝJÀuO•S‰:{k5bsbÚX”_}Õ×äå¢«péò¿#¿Ôn4¾«[?ldû‡ÎÝÅøÀ	ÖRIÿ7åCàq%á¯#úÕ~O-V—MögÇcDs;nwxøšÕ_H}(^5UÍÁd¨*ZB‰¯F[ð€>Im_F.Š>¾¥ªœ%áƒaÙf6žb4ÓJ¢¼à¯?×GåñïQˆ«·Cy(¡U×Û×ÌaødI Vg%pZgÀ,WVÖj£–”.x+¼êŠÔvTíÛóºþèõ¹‘hsïå—:µ¶P·ÅœZª"6¸ÿpuƒ°‘p¹·šêÊþ‚–·DKïéËÀM¥úRÔhÓ,K¾_ðÔ|û‰ð4ìvÑt¶Mý]4l4¸ûób¡Ñ°Ú{³0Pù™¡_Rãnn*+jï¡²ŠÛºF Ö±}a‹)©>ý'Ù,<×Sã©ë1ä×Ï^š?³5ùóØøÅÐ/ƒoi°@¿yLOý"ÝG!½§|bÖhî~?(bÝ¾x$q|Ùl_ØÃ•‡û•×X¥ÂÇ~¬R'Í?5Z‘î/¯~hBB L!&_*eBüÂ>éo?
zÁ ?"ZV)_**ºö4¿ £þö“I˜ÿÚlûSÈ—-î×}	Â%µÉúËÃÆ/ç(pC‚ù!™àdŒ"ÖÝrW5i¬ö&£øöah~á$Q5ëuîhšbÏdkmîÎnÁ0Ók0*‚Œk‘Ó nñì+@9el“CçÓ<õ]kqu¸ù6>.å ¦…-î€Îs+ágeksÝðÂo]ñ’xÇdMfQÚq£‡ŸyL‘ÅÓš„©GhªŽµ/U“Â~šL9yžPhòð#fbŒAÀãÌ†»0O’É¨Íe]ÆºŸü¨Ÿˆû?0GmÆÓb8ŸuæZv[Mš‚Üºú%×ïu6rÔãâs?ûŽª^«‰Òy1…åaÄÄ¡;WûN›Ë@ø¸Û‹¸Ë—ái‡ø•w(†îˆ=”¯ÍÛ¡˜—Û¬°.ÿ=ÔÛ™$@Õk˜Ý‰–ƒ­»clGÂWÒ¡æìÎÐì³»•œr5Q¯…ÇM½o×÷¦W"O“'‹®»CÑ] é¾æ‚S¸×ÂF#{ð™Ô'f†›j[&ø´åÝ<9Ãæn¤‹-…FéB=ÂÉ¢ù^¦:fðY:qM8æOšKÍåK<Ÿi§™GÆQO2Ò’ŸZã­OóýÞ³ìã"Û‹&'iŒáîÆ‹,.‡žgw÷©½2×‚jÜÖ/C¶ñY¤iµÌ‹³sak*;„_õÈÓò~ÉO„0ªlŸ£7öw³I2É	æÔ#K%šT:U¼o‰¼áÂ œ7A®F‹@Wê	FÅÆ»Zzd'rhÖŠÅ¼ªèP5Æª¡Ô`Á:ëìGé9Þ{ à61«¯]%ªÒœmà¥žHÜé­§7–E¾±Ô¯Ž)^w/©&8'.ØÀ…es#Ä¿ã%Z¨ýl¹ò
Ì3½8H°ÎÄºæÌPQqqÜ‰àéx¦Uµ®$V¹æ4A;‹×²"_<öï ‹{
OÝ\•7Ý½`š–”$=í<Áþ4bì19šÂî¥hº9.N=ò3úQ^C·½
2ïò´[Lã˜aö˜.@ÞÎ.úŽj]d÷Çi4ùØ©LG#áÐ¥²E×–‹pÛ’š2žÁÒJÚºÆªµÎÚóôÚµþé‚›{ð^Dð– LáðÀGUÕì!)XJáa( Òuû[zóLyE°w^"é-ªÎj§Ã-íàÁMx¶é2Æ?š$@qXØ'³ÉK›¶LüC_pvv$¹Ôlr‰ÃŸÓ<Ã¸’øSÞ7ÛÒ™6aÎó;uVÄy?âñèLTìEù0Nòýerj ‘§ èi‚oˆ7æ,8ý[L‰Z3‹nLur`!Êžšn[6V¾¤Y¹$»˜‡°~Ad8Ï³¼Ãñå<KFOÍ ìô~O¼<µGµÀHðí™Ýôs¨ÉÉÓ H X×jŠÃÇjHôÝ”Üi*Id4Ð[Wüç4Â`ÑrÀ<EˆÜXÇ5+Ÿe#„Â÷Û{»û§¯WBr4¹b7XŒ÷:5NŠø¤>ª¦r½‚¿¢0Eðþ}4åˆ« O§
;6=ãVâj´ór‘`5… ¶nÄ¢$óÐD×[´Ãç~ ÑVÜí áƒBËËì×q:Sá8žpäƒ‚À–—µ—6CIòLº= Î¯²!Ÿ³Xø‚fº£Ãø9‰/øÏnQô
º9F}¨ã% Âÿï]¹^¥þþd‘Ž©xÎ×˜¨ñ-[íõ§Ü¡W^vE_éX…GÑ•STö£¢T—³|‚¡Ã±c7K_]óæñTuósÝp ‰ú£Ñh+º*øpÅàÍ¬AÀU ØÇqÞÓîÙœñO¡X\–îÓ4)»%Õ!$Ã<:ÆY Bü¨§:ÚéØ£µÁ-éÙÞQÍáÊ‘¾a`¥¯õØ[~{¨ÊÈNa;ýBÂ’¿hÀÂ”à¸mpúøÁKõ\hŠ[/òèIšD‰=
²ëÿ}`"˜d¾
àÜÒ²˜‹&
@7Ëê÷*ù½rDQFï bœ™ZVâ_ôA’ò,ÞøÐà=þñSž§ŸÇ\ôë.ÿnkp±CG)óöÄÿâ·	,%\=R‰Î2;½è®* WøWWpW}X5ì‚©ÿÃ“'_]ËW"µ-Ë±Éox»¨¸šmðŸ
†Ý8ÍiÒí^ñ4ð´	¯égt%¥C–úu½=ÓùƒÉÐÔéiœïŒÑ/5`ÎJ7aüb8¨I‡„êÒHuRÔ)nPÒ”W‘dTávúY–ã&k'fÇ°sž£cÝþ xt%FY¾3ªþ;|?ŸÅîÅ ¬ð«>jen¶ô'““Qáw“ßM¾×Á7ì«kÁWÃN9èü‚,ÿ ´ä¤ ‡E~åüè—Ö'!Åd1®ïT8ÁŠ ‹à29·Š8K}x*ä@ØXWû±ˆ•{¹õC÷€ã|˜DIÁÒdò1æ_D­4œ©“yð—ËK"ëzU>ù}ø¾clÓ×Ùaè»qP;`8ü™‚®ê!É úIV· á£sdÏnsntxÔ‡ÝÇ‚Y&2“‘æÍqAªÂ ËŸ}IòŒÄ!¹”IØ‡o6Î“‚Ç¼~“Gl£ÄPè²i3O¢QôâÖnúé‹ì@Yådˆ›o~7y7Ž`‘ëó±“,aC^Ýp‡w#6çf,VtøéŸ_]ãtß`õ{ ”“è<ËQ;˜§Ñä,f:7+£ô,.HUýF4&@Ç¬+1Ö)ˆR«§¾XxìtTePª„N ÂýuÁfÀOëâÈ}yÙÄ–æ¤Ìe^G oy˜IOÈ©ÄÄ:b×¬Ÿg©pÜúv÷Õö~ÿûíýƒÝ·ïß½ÙÙÚØÚÆYž©^ˆ°gvÏ¨g‰pÇ¢—ˆŒ´Ó®ˆŠã–Y}Œ²ðêu+ÄbÝýY¤ÀÞ³ÑLµÓÍ¦qÊ	ƒžxU@êJÄ¸OnWâ‘5ÜE>°:9øûëFîkŠ’=4”lO|ÖÈ¢¤äñžÞ\Õ^*ˆKx0Qíj³¹1íÌäLEaÏå”©¶>Ÿœ¨Âs.Ó+g"i]€ãô=„|·'hVÍmÐèh…ü)ìŠS‘§‚ž$¿Ç{¡%?2€½n˜g“ì4ÆÑ‚…‡•8èÝÕËUaÛ£>¡q9•[{gŸí³Ò©ØØŽ|9„«Šdmî¾Þ~»¹³ñÊü¢'âÅ,ñ‰#ŠÚÕ;iÃÞ[CU˜c«VÂXÍïMudyµoZ½‹)dúôÇóX°fíúÀMtô¦¦Öã ¥n Òó,ÖEô Ô¾q6÷€ÁqÓ´ó‡wû9ètíòP¢$¬Ñðã)?w¯8œW—Pã‘ÇãÃ¶‰u"Ò¦YQ.	,à– BhÔ¶ON0h=+Pâ4wÖˆmom¸ qŽÿ°¾+Ub€˜6ÞÇ·ªc“Ñ[Ù	#YZhQ*ŠòílÂ£ô}–<€; äns¼ãzOµSïyƒFµ/ê›dÉµ
($€ŒqÑµPÕm•uIéBä·{Æ­àC±SØž6§ÓEËN/*•ìCÏp€R¼Ì`J!8qu+½ÐÒ“S+ç“vpiii	%5=l•+ÎŽc(«’\[ TLÝÙ?u·¢«¼ W«á¬
Ý˜/‰-²¥UgÏ$Å¯Ê
}k†¨ÖwAS=üäÁù,»¦Bsô/ä!Â«x|ÃdXg›¡Ó1›ƒ\ÄÀ(,#üÿx‘mî¾zµ½y°³ûf¿¿¹ñjûÍÖÆÛÝ÷›»Ûû‹Š.cpM#ugÀÝøÛ7T@0sòï_¾&L„lñî}ü¿Ùt]›c7u9ó¶­Ýµ½©IÇN^Ø€­âìÓ?4µ¼ wÏ™7Q†ÙÁ4@‘Ng	pSj»3t£ˆò€å§bÐÂ‚'nÜZpÌ•#¼i’R«W¨Qlµaèˆ¯j&}±U=AñU=ÍbleÁ–Â­z‚Ëó»jB¯7-üV#ß\‚o«^@QFŒ•}Ì £xî «'d‚â§¹)öûM%URÒ±–H¹b};±¹Uöªð>:Ü]œVOP¬®#©Aqšh^±ÚîÉ¼d5,ZÿÔ´õN¢´zn‹¤Šœ,+Á:ÀSŒÛQÕ
zzKéºuq›¦: i/†Š§õl‹\­ÅQ•ÿ,:•ò±ª†ÞNÄ‹$ä7âíÖóÜ¦¤Ï­B\$è¼Œ’4–ôOÉ¡KR¨P"ªw“G3Äîh£f~©þÒ•löÚÃÍ Y)tJ':A×ÒRÀ.ÖJ7˜{{2
‹6/“ñ"kktM2M8ãmš—ñð,âq¿‘ÆîÐ/BÍ_ PÃQ —t²A¦ÙP[ê7öLÃ`(Qšü!›ÁºA²Û8±°P{7½~•/.0Îž>ü›FyÄ
Û€ÎfìD#®°âH•_ø|’a Ï}’ÀÇâ”úGø‰¬›a¡úw®ì²¿ìóüùÌû¼…Æí·y…ÐÀJ’Ç¢ã(¹Ì<¬†Í–lÄ&JCÍÑ°V2ús3îî?”;°Ô=wÈ>±ˆ{{ånNÿÞX*å2s¢VÄ%jI³YÙ­Ô2/r­m–&Îhi”«ò¼Ja—¶È¹E¯X G=b§vXð ¢/ùš–$ÚX>ãíu0à34v“u¶Ç¨£…'lò­ýÓŸFò5šã7¨éy—×Äû'{B‡tgÓMµí>ÝJ¤J‚TðŽ¦Ôæza$²68hšouªKj8e·iJMÉ¤Ø¸…¿Ñ ^¬üæ^ƒjLÜmb‘„\)ÖÄÙvÊÒLù¹ €ø“Ûü’º#´ßŸDÇ¼æónÕÛEÅÙqå#>¿)lQGÖK¾¹ÕŸ'ñw¹TòÚÐ¯våCZ/T+(î¢Q/š#›Ùl‚jz(¼ë¬+ìÊíÓnÊ×KJo™Z…‘å£¶I¶òÔj÷E†!ê[Fv§]að|:_»t“ø‚Ìøõf¡Š dÂàNy –u4“ -òÔ«áñLš wõ/*J&8ùˆŠ,R9#1`‡PÿËàéã¸Œ$±ä/„13Ê0ÏÎ¤æI]®)Ú3‘2å°š«yÐ«RV}"ïy”f¹©¥¢5žk7F£¬2ÅxBÉo¬ùqíÝÂý³raùÊdšéCdhDlè¼§ú7ôõ‡¤HJ5y±}Å€öÚùd÷œ¯®—qíü‹YnÈ¥­<EÂ]éf·<®OÎã¤ÒBJ–}f¡¦UG÷8³½·»¯w7ãÁUß¿}·a,L½Ú’Y×ydsòf‰¨wA×»±õzçÍû×ûÛo¥&0”íåÎ›7›Û;ow”\‘Õe0ç.`~ñr†5’šK^‡:°ìÞ„î“fðÏ•íˆéÆ@WÐoÈžaaþmQà€_t~Ë'¶
	@<1ôsHv˜&ÁŸ?ÔY}K[¦ºmÏb»$%‚eé6JóšôP	¾ÉºÙ!ÑÍ+÷_š“'¹ùèÆL3;JR¢vÛ–K$°uãS¹}ãC·p"òPÈkýÉË/™ƒlè¸_o,le·ý'ÙÜB›éÜ·ë’.^Ó)ºA6u‰ä¿C¤pMwì½¸©CVîù»d¯é”ÇÀ-,ësòÑ
‚\^Óð*Ž$ù^b*·ÙÂ¦:­ÜóƒÌ*^2Ê…¶ê’È{Ë‰Â5ÝqÞ`MV—Dy¬qSoôÙg£›jáÙÜ	ñÙÍñŒnU+¬ÅÊÃ‡´ápçÁª¼|.„‚¼|›ªBàÖ{°z¬ GvDÓa’·ÙÜûÓ½ÀjeïÈmIÙ!é…¥ãR¡zy÷Ö„¨b1Ì'á–—Ñ ]”ìä£ã$MÊ+s±©`'°6¹qO×÷ÑveþMã†='“åS®ŠþËáï‚÷Áâ^]øH,Ä]oÍ¬ó†-ë—Ù«ì"Î7£"îöú	ò.£¸èš«âvŽžaäyœ«š»’§¤ƒXÐ“Ú½Œ¢<G,r¸¹n«C=^¬÷4 »	ªª^,¸2v³Älà7ÝÕN4«º	OKÚ±hSsÌå—Õ%ºnAwÉ‰o0ƒ™¯î^`ÊþNËwT÷kÅFÛ5¾+’¼²r¼Ž,«–7¸•ô!–ƒ£0Æå`iî[µØ£&ÒÃ³5»¼^_Jdx¾Æœ6%	®\}ªèÂÜÕ¶Wãx½6'vErÍkÌ°W‚›Ì›u)^»ßÞ‘°]="E
,Â$Ï	_ÇãÌ’(•µzÉ½Ó-Eêk)}Š¹ü~¸•Um;Ê	®&½@-S€p@!š]2õ>uûôJzOáR@ .“I2óNÇàïl¨Ý,t£áp‘ÉN‡ì[Ö•7"*g ae+Ú	ÃŠu5ˆ´ûÂ#nÝ²%N´h[B¶í·tÙ	`Jâ]3UËâK}ÃVWV€/Ë^bt÷î*:øë¬t,‚s|up5Þém<ÌòÑ3uC_h5ŸÃ¯oDWìéÏòíhx¦æß¾ Â/Tsƒj¿-òÓ’®yáÐ@/"rõœîª½„Êz®áÈ¾t¥4C+LI¹:üøt)Çy”ŽÐiGøŠ±jÚ„å÷ÛL=‡­Z"„‘U‡º•-iÂ5©E$Õ#ÅÏÈªifŽá~Š@+ÝÂI§‰1‹Ä-a†eF˜'°'‰dsóLx>DXÈá	ßÂôl™%ï<M˜Æ9çn\LÅ³¦&,5uÝôHßŠ,/íÙ1ïÓq_Ô¶Äiüê™ÁîKm‘ú%ÆU¸cé÷û‘À+»]ôçë8t[ü¼Qg×t	-

gñ÷"J»ˆÙn®`ñÅ‰–ñp‘ûŠ$k.F]¦mÅ'Ñ,-•(AÇ”¯•+ôJˆ+šÝœÄYê§€6Lç´T`œAÞmF/)\0gÏn ¨ß²¥Vs#:/i¦RßaŠÚJŽúf¬¼n3¾Ã)(Õ-š9Iš7SŒªÛtN¨ºéµP¦™‚¶­¡{ƒó”°&#OÐÌÄ	Gì“>¥1°,¼‘^@N7…s&í#G@¸Q—scàŠÆÓ®®ïÆ¹À—[³iŠ·þb%\ ¤û*i±æ˜WÛ7[Ð&ôbÕ…>[f¢ž•£Uš$‡J%#+ë ~˜ëZ*	2L*ÑJWsÝÎß}ú#‹/ÑÔŽÞüÀ[ê1¦ñã„X€ÕèÒùœ±ro]’¦­ÒÆ]£V2Ävö­žíµ	(š$Ò[=li,&‡·˜¡åa¶`FçšX^fÊ#dès¡äJÔ§°c˜è4ÁS€oì<RšîË­z~ð/yQ%)
kÂ™±µ_)J…5¶¦úÄr„ý'ÌÊnÞþ5Qéÿƒû âm­…‰;
‘A}7Åo¬±-ØÅˆ6)xÏÌmÄÉL[Ñ?¥o¶lø6>Á–ãZÛÈ‡ýÅ[ZgáÁ.ë¡ >:²°5;ÄT”êq¹vø2žÎ,åX [M²Õ˜ƒß´ZOÀGMFÊÍ]Pt	q+Ø&Ï†,*ÅÐ˜muµŽ½,¦½y‰Iw.3ˆcSJ¬éWy ©>óWú§ú$›æÔ;˜Ê&hz,ª²™4›ç¶+l•‘*þNq[×i+¿m—Å®!Ÿí¡¸öôºê¤:x8x®:cþÜ'É5gºõ§†NƒÕ¦_U¼nå	[ÝYWí)VýéTÓ¡SÍIR«3¢Æ“Ÿªƒêš#ãð	ÂCÍ«¹oY³ûyíe’£ýmûÆ•u9jäJNPÔîÿöíÎÁ¶ùXËÛ¸<œ¦°Øz *„ÇwÁ¨ù<™qP¢Y§§i¼'¯.n”%èÉ06'/¦Ü Ú6·Ô1Îßïˆøˆ¥¾ø9œåè2ÈnOÝ`åîÛõ§Jï¤Ý„Ä—å\g¹àÕuHztdÓ’ i×€½ÊÌ¼XÕTªäIE…ÿaÚˆ?¾ß-¿Vd…d“¾s,Ùë- *IJŽ4ì5 T²YvÖ`mËìiáÊ×|†Ç®Ûf/°º7;äG÷ÎoWŸx—q© Ûé7ôõÆç,5ïW)jÌ}‘ÎÌ¯ÍÜy+Õlob6IOA€F­Î,å—ÙðîŠ¾šÄ"©ËŒÅú2Ó8'Rõ”:ó(ÓÛÞãÌ¼.tœ.Õ2ªÀö(/XMC4ÓbEgTˆ‚°w#6OÖ¢ 	îÛ½¿!V¸èïT(²Û’§Û­'ûb½©£f…*4Á”Ñ)oEÕ¬&<ìN-Ú_»†¶5`åµ‚.àÔyÓsrðŠ‰t¯Ð!oáux—{¬“4p êÛnh¬ßâöR¸ü¢Sy•P- ø 5 ·[@#¯ò¶«G0ÈúÄ£í’™ÄJ÷Ý¸;ßç<(¦Z·d§õW¡E$ÖÕôA–0“ÂoØW×ºº›wš%Ñùæ™LßVŒG8fNqrŒwe€yý0°ôÇˆÅ—ŽujJÇ¶Žî¾õ‰‘uñ[LÒˆ·Ù~’`vj$sµKô©z«pÐ©!T1ž¾‡<
ÀíËiÆ]’ùgÓ1ÿ$œ¬cG~€£-´à(d mV£Ð¨Ã«Ø™|úÈL{¨oga’fA×òû+iÎ¬-nÔ‡]![Šïâ»/§«…8‡YM2«‘GIjFŒ²íËaœvÄñz¢¢ïù…·ŽçÓ_ÌÀÎXÍ€>aÙøÓ³_¼~µƒ!ß¶Ó‰ÖsožPÏDã{±Þ?\9"w0Ñq>˜ð†_½çáXôB«¡X'ËözÐ!.„@ÐÍ³Ž¯‹¸7}Œ¯
ãçÜ£#ÊB‰ßÄ<H„<ÅRXO•ScøŽw–1[è’-J€ê„*eåÁ`ÂÝ¼GgP·j³¸Î•`~ë_µùõ×Øè¡z?²wf}gÃÊC«£÷‰e^]š0ÓO]ê1§kÌÌš³F$½ÆHžx§Ú±Æ'f—×H-Š k¨Ós| @òàèiu›89nû6ÌýÂI±©—éšÕÅÃÎÐ¬Yèš^Î¼Ÿ@PàªMñoö±sdÌÀ¤Ð}rfÇhÃÁ4!pF˜q‘Rxx [côˆRâjíéø =+Üž‡f{¶C*º}œ¶ í®œzczÉºçÕfÝÁnSßP_ÊB~ŒšÆ +±`êXsˆGè*%æÚ“„ûÎ9fQˆªÓžaªÞ-wX;Ú"^NVåÕÛûD¼Ö‡Y!~'¸.µu^
Ü–uÓ'ð{Žv¥º6B¾ébÅ<S=©Ž·Íè¾Í—¦.OÞÄ×9F£˜_ŠSÎŒáÉš³ó(åò‘SôóQ%
=¯A#È=·
\yj})>&Ó©ûA¹	‚öD!Œ†´—”Ú’­í’øfËw—Ð¡&?ÃvˆqàÀ^<ÚF‘]ó›êØ€x…3rOÝÅçðŽ$Êj,ý³¨è~øêÚÔˆa©Ü
´d"y§†àrÖ9ä\‡¢Ó.‹ z	5ÎÝK¦gùÛo-VÁ=ÇGN»“óÿËÓ‰1ŒØ¤Zºa2d©lã’.€Œ§°J˜b}Ð	7,9àYCTô…‡ó›cÉùäÙt®úR#ÙÎÚ²vãéÓh/]-}§cé^/Ã¢cö&:ONÅ™æ7Ë
Lnñ“4¾äD±„¶iqŽ!ë–V1ú­Œw/*ÜíÃË”g°‡],ã`œâÕ•v±t’”$²¯Ë¯©$Ã*`©í>£KÜbX1YM¯¯‡{%Vã!XþŽXî?¡A{e(e¼×ÕëPeâìClú¦‡AXçÆ›¡¸Áné©úÅ3=\ñB ª‘¨öO XX%Ù¬©µzö"ÊAæÊËG¬Hþ 0[ýÕ×ùd¿¥†â¶÷£ñÎ=‘ÂÛÉ—:‰¢w_î¾JÐÜ¾nî0G¤¼O9išBâTÑ‰´v¢7ÒœP®Ó<1üg	¶›ÈH1˜×‡,=%¯ØeJ^¿ãSÿØ‰þYŸMèŸñ2)Shð€ÛÔrpüÿ   ÿÿì}ÙnI’à{E(QÛHV“ÉKT©Ø<ÀÒQ­©¤ÕQ³€Z(™Af”23²#3E²9ü‚}˜‡}X`_vûi°°/öU2?0û	ëæ÷a~DdR%UË»«Š~™››™›Û&§æYä©CÚÚ±SK"ì_	-‡ý–šgïKüØ±—~½Ñhu“òÐ@¥M·g°ë^YŸ‹-ÿ€…Qú‚cVÆë¡s£sÏx‰ÔýÎ?Pf÷¾à0"P«ö8ÐÏð±B>ç•ëd^“•Yt°Ì+åû.áR‡Ëìüƒ~6œÆ]’å9«·°ÒN¹áM€ý!9W¼$´Ó?öºšÆ nR9ú$F™R´EiÏ›öXmhÒC@ò‰ERpê8ÉèÛzË”y€}§ÎÙC¹KÚ¯ÝÎ<ìÒižtÀb¬hÌÄéN4	 p%!T‚²ÚXl;“òðŒmd|KPg
çcÞô»â’`±ˆõ³‰ôƒ‹BñçùtVžB´âÙyQŒ¸/¦l¦Å¨„Eð4È™±R¶Z DxdìÞŽ·E·M–:ç7än§sr2àd¬\c‹§`Ì`å›ƒ%:¤ÏðQ"j`FWÜÉåúª“u|Ãwu[t5¦±X‘£ù0"ápsýŸVü=†§x+SÆ#¯,4;§‹•I(‚½”ˆ‰§CB$eŸðY?Â‘Æ½Ó	HØféX¯Æ‚"´Y8Úù?Yñ¯òtvIxÈÕUv^ö!;œ»åz›]ûj{Ü»ž+Îð]^ò™s‚Çùe5ŸÉC_[–ð²œ0»÷e5Évì=¶4¾@-§ä¨Yt7VI?ŒCÌ8Äìsà1Î@†g™ÏþÖÉ° ³Ú¹1Hs›ÍÙ'L4½ŒŸ+×~}ÓÐXºˆÊnUøHòÙ¨¿Kÿ®«søÛ ö~FÕQ])#%ñ²ëNÖ¶3b	Ñ®"J&„–='â[·]Ç=tm÷[Î†‡1¡¼ç[tHYöl˜+ÅÜNÖ[H×©Ù B˜%š,ö¤,hD%®ß/2êµü)ÏŠ?ÏËIc’ )ì‘ãÎë|’Â„ãXeP']ÿNcTã|ÝQÍŠâªhU0i/#	bdg¢QN‚²I²£Šl-îÏ]-º(Lk¨_§£LI'w\å«(¦ö¶TÂZŒ#
®ô`#§šGëaªpEáR×÷ vð(tù‡ŽÎ]¾i¹À40ø/ºÀtŸã?Æî|ÐÕóO<K‹hÏj»kmÆ‡s'fžS0ö#nW¶u2£h¾¼» u¿ºxXÖ&ª÷ürË+/Ða
Î¶ƒ”Š„,4å6¸è…ü0?.†„v6LÝ¦7PŒüÓ³ ¶éBÍ½¼:™×Óª^›Tý«Æhü«	²F3
GüžÙ'5ï•`}‰írÐ",©Ø¾ËONŠÉl¿Ó»N/V3øöÁRjì¹¥[ƒ†iP‡ËÚÎGˆDC×­ñ–ÑmƒcûD±_K•×X[	˜°7îWçãT\`3öá¾9||@ôFµ ÛIŽ:žëúÍ ¡ßñŠê	ûîžÀ_onL.Þà²-0“ùV zÃˆ†¨ºàY1%òå4¯qÔ‚Y]þÊ÷¶ÙY·ðžÉ§ÕpN`>,NgP³ŠH‹ë[ÙE1:—KúÀœ¶g%"Å7`”|@oX“!Ùì¢Þ§†ŒY5g–z½^« îd¸IŒ†(jÓ-W|!kt¥	9m,"		ýÀ„,7Ùì5²Ù1$ÞR§‚Q'óé.X
’zÚyôöSŽpžƒÉ/° ·ï=²”õIix²Qâ»€¥Çušâ«í„±t—[r'R|å‘uÇÈû¯8²½ª	µÚb ¡Ñ8^VàèEþO >Ý[g_ S_¦1û5¦¼Oª4¥Z®Å‚°_¸þˆ¼ôÝ*ù‰)‘N|ªX®‡ÄÔÇ×¿ªi¸m¤çúÕá5¨n¦Ä!Ü>ªëü²Á¥1†¿f0"íe’™å»ªùxeÅ=%bzj }Ù]öþR{Ë³¯`gáª\?|>ÇÅ.ü—²¯ôÈÎiÛJÏâgí*¡ý³ß\Œi°™úQÇªl:õ?Ó[1ülô_ÉMhŽ?š½\z}éts þô×^l¯¤\gÄÐ¶XÎÎC5æº›¢¤Bw¡FNoB_­p×Æ5Ö¦Wséè³ìp¢¸)&ErHÏ×FRIÿ·žÛ2û*‚œþ]ÔˆÒQÁÆ¯‡åÕ›à4þq9š8'G(~-pÊí›÷xÆgàŒïŽQÑPÊÉdÔXšÏD>±­?ž(Üà¹bëÅ6¶oÚR›ûêW²Ð®në
½¤‚HÍ~ÍJ=–cðŽY™’¾Ý¨*6,B`÷F‹&ƒÚ"éÅò‚Ê¡2ÔFÛû¡t¥_ÒÕ‘ÈÛ.cx(¼ø®AêêÒìiN¯êù.ªz
KzP\†õë›»*sb§ñÈSQï˜YÆón…™| SO·F†éx¯ÔÞšwÊm¯ƒ}Ò‹9[Ã›z‡^­¥V”{Q‹¸€e—gä‰V“ÆèEÈ>2—õo—„Ït qœ†rh¤,âAàþÊx­:WxM»f?#/‚Ûªg‰ÛL²ƒ_Ñ~~ë÷zÆeµ<¦°^Ë2Û´¿ ¥Ÿ¦¿Ñ­#®¦|ÖaJ¢ÐÅ‰ÔÊY™Otçu°ø­Xaq´(é!se3"‚=^•Æ1Ðêiq|ðÂƒð*Nh_·èÑx-<:¯[xˆ€î6 IPZÐ¥ð(µ0vÓáŠ"vÄ‡Ëµøþ\Í'¢åÒˆ¹ÜP82·p‡Y¶þ 2SO¢¬änæJ¬"MD+í:±'°) ©4"“HIž6¶ÝDÔ©*<,ž,o&–@+²§”4ªXñ¦	ô–š`+‡h#KXO2“Ø4¢IYã“@R³¶›‚ÖZÒ°@ÒÖH3?è,,’º5Ò˜í¶…&p6ÆãkcÍ¡i\±bäæm%$sÅ
¼›7MéšÐ]ˆ4´LHûŠO®@Gi¹®±rˆ4±ü÷&ó	L"5?vpþ,Ùí&"ƒ²çÁ\?n¹ŽÉ®xÂ^¤!¿ïá6`ïØe›š7‰k¢ëéÃï±³òú–0ºp)õk©ùûfÇ=ö©ñÊ~À…ƒ=Ã@â:‹¥‚èeOK€QÌù&U¢Ü¸_1è@Èøu9~·†ûipëÀµ!¸Ö{†“Ëµ-^Õþ*ý7Yƒ“w Ã=/•ê7°ñPÎAÏü?–d-3mUt5ÃŽ­eÈíÚÖÆÆú¨vK‹ ÀZã?µæøÞÞ’´W1þé³ð»Î]Xšç>6‰z.ÔŽ5”2Ö}Ì€ëó®ùÖ7/‡@£åö«W"@jãN®z`Ë#>Á„Šù¼²èÕ’gòb"cÏÈ1]Z¯ë•y]´¿C¿ôˆ~ï„½Jù×ø÷o¼zø×Ø+‘W˜Æ€ób}Ø×EM³¬Å…“0ãtß`ke…ßE ¡ïéàõ‰eÿÚÆò*n‰!¬4ÅVb‹èª!Îˆ¾PÌa…[™QdVö/f`¬„X/+ôzŽ4å Ä\WîrÿAJ‡5	¨ƒ¥ÂšC9CŒ/ääMÖßGRä”ƒØ‡™®©š~·ïNb“Ýy™{ÇÜÈÞ»¥'ùäY9óÅåR@RLµÂ·ÿtQP/—M4o.páÜ‰53\jaê&~ÏŠúÃ¿T}ÿ–ô•ë=,"3ØCÑÑ«SzãOÃƒ•÷ëÜ¬C'\iß?,GôÀëf`5R­šåíZöU|(¤é•ë·>ÏqnÖ ˆñ÷õ¯³'Å,§Ó<¢‡
j|)¬üêjßÜzŽÝs¡÷ãÑ(û¡ˆÖ…Þ¼VjQkŽ-Œ’\	ìµ`´ˆ€Lš&Q{wµB
Fâ€Îb·12³Ínƒr…à9ÎlÂ’D‚„`üIÀ?~­ñË­€Ú)7´!ví¡JÏ‹é|8cIŽ"¤©áþÕw†i75ûòq€‘&ËøìÒl/à‹"Ô¶‰-äâ•ÞÝ f]ýauŠ)²©Ö†¥Nkmi°w³.ýP%¡fyß‡TöàýK>­”‹E2?¸´9ãG¬2~9<döSÅó¶ )®¤^l!ÔÀÆ–_ëì“Á•°À¦e,2™­qêÜðïtq(v¼ðyw7Œ‰Öã†U+™¤S"Lç­0þJÙxnñÃr(^Mh Ï6ãâ8¨ÈŽ³€SÎòaydø?ãÁ|¤z*Ëñ0dV`+ùëzbý…VLGUjT×2yE¶dÌúÌÎžùôøgÈèeøby´ì¢üKF ÷ˆuPè–P¥aÛv–…,9¡è+V&ÊÃÞë‰žš8Ôa?1)i32 è2ø	ËBê$Ü•)v„_X1’^øK0Ÿ(T›C«Ó ˜·ŠfÂ_ü
;„ÑëŸ6'?m‘ê³ã¼»±Jÿ×ÛØZy“©=KXá&æVhYzœà¶KoU©É¬H‰,¤%¶»Iú°AD[³tÎ×îdÍ1^=ùÄZ¬‡3$y™3TEnïäQ{ì»qód½°ËJ4˜ÍNÀXÙ.Kx½¤­;¡ï=NžÌ¡NÅiÌp âÙÉ ¯fÝ˜gU›U¯@à`ùû’«¸b«ê%¨²°>^@¥-uZmªO€¼€„[Ìp÷R¼´Zòæ0çRÎs–ÖwCî–˜Æúe¿•^£VÜÜQÑ/‰¶  -ð@:6–§êæ˜Œ¦þ3‹óeÄ>H/¦­PâüfÕÙÙPf‰?šÍÀ£b|"¬‹V©“¶©Ó@ÚŠOÇ¸¨#2Çä’Zñh7vj3úÙ1TlJ7r¢QÚ§v|¹Tâßœ‹ExØ7ºy–xˆ¤Qò—0[CB®%N6‰Ï¥aß•’íC;³ìÑ\>/þ<ÏëBÜ#n-Sô>ŠY=µî$‘«5¡ž¬:ÏòzVž”“jNÝKŽæð¢Hæ¦©Ç¬õ/Ó(š6€å”Ñ²ÅÐG3qóüzs“’xÀ3ñ$é*úHV¤Ãµ6Þõ¯³ìx–Ñ60J\yúrŽ´eÔFDØ·EØtÎù,?Ë§Ù$îB!ÒLhçkç–«îkqVî<öMç„¢¡ÇwffÒ@ê’ÓwÔ™JÆ¬
8Àª69£@¡çs2ØTÉE”Vb*ó	ÄGWƒ÷™’¤ÌXá‚E‹šq^ÐÚTãŠ jö>mÞ@³CTªø¤JË¿(ÌîtÔ÷&Š4ú-Å$Ul¹ê‹¥ýMZ¬R4åtÔt§A	ˆOwŸTI”Diºs›“Štn¯JÄÁÓø4ýÈ•~ÚO>H1VþØÊ4ñÂlÎ2Œÿ-pu9ë\Ìú#²wüÖŒ×ß^Íî¬fwW³Í›ÓwucîÝ†w·çÜ”oØA¡²Ó^2ËnË°Û±k›3äqO6·0á0û&6Ä âåì–fÜ¾2,ÄéÏo2uÉ/ÀéŠrùAÜKÚ.‡º;Ñò˜üM³øF¾Ùzò°KsÖ¾‚››yš÷…:÷FMã6+v•ãýÎf£ù©ÑìFˆ‡~3q—:½6YQ'4\øÞ.ì2š%zïm+H+5j¾;³;êº¤vÐ»ðµ»]–Ê¾Ú1¯6¬Ëe\²¡÷±H8viç€kµ[Œ…›4ÃÇ¦à(¾À„§q„â·ÈêöL°@†Õ|F}qÆÕ¸Ðcnê?|	»ÃÅH·ðt>«£a±TIT·9Ñ,íÃ(Jh'ˆW×‚m{ê5µ6ýö·™þ»•Ë¢e½­™Dû½bŒ^é¹þLqt‹˜x¤ø¸éÉN¦rš]›²›Í,Ç6B1$ïæ©W8ªùÄ¿1Bè³WŽÎ‚Ø5­Oö¯ ZaLÍ‡³ý«·ÉwÙW ìwÙ¦Ï·­Ê³ŒVÇ?˜N *áý^§E]6T‘óØ%‘Yª5ñ(T1Hö|–¬H)éóüF,ðñO
,½Ÿ'gÐ0þ¼ßùéx˜ßÅ`0„‰W“bL°d\¥  OÁSŽ§Ålmƒ%ùÌOÞ­ßÞÈªI~RÎ/aX¶ÆänñÔÊ
ÆÇ”Ô!<J‘Ñ.ÿ©$2Fµwñ´“Nbò
ëyÀ%H?—K@U½tR¤‰ˆÃá’ü!³ì),ËeêëwðóÍ´†óxJ€\Dð¢f‹v@è·p÷Œ©á¢ù²<@á§Ïn.x0ÚçhÄD~Î’¥aö'	©©5$2¼6¤q¤1¶Ñ\Ž" ¶.¨æ1óìb˜jjE2C>M
âl/‹ÌªÁ7v²{Ë¬«„¹Z~m”iwb)S‹“oBÂôBmÍx3ø(’¢Ü.ãV‹pëCZÀÛe©’PôöPŒôl$¡l8NCm’ ÍàIIš5ä%	5€§&aoTüwû­ËFÍàò†ÿ	Êm®HŽkpm"©ÍÖ†NLPFb·q•ð/4†Yš‘öèb-Ÿy™zi(¹í½=²C*ßö‰/~w,_’ò¨ësºÉ3~/WŒ	5#´”°ž	!½ Ö…ìGBI+ÔÍÂbÑáZï|ãÚŠÙ«$UÐRmÑ(µ§›ü|–äôÂÂ§ÒÌ‰ Ú0Ÿ Ilöf"À K4«}>k¼Ùc×p*hð¼M¨CÇcú(ö; :Üsy=£!öÖgƒÔ¦€ÆhAqšUU5šÔÙ¢Òë…œ{­æþ¯þ‘“ç5†ÖžEÞ›WýK¬¡¦™3Xk¾;›x‚(:²¡F0|2Ûå†¹ƒ˜êâÙ+ñÏúÎ
U2XSIQÄX‰Åãý…UpöpóÊN0‘xxŒVLž­ØµQdž„	$FÉ}·Ð²5‹Îµh|®¶ºZÆèj¥+§«E¤®,!VWj´®†ñºtµ‚òë1¥y4LWŠ]Œ?T×R·C˜/‡›¤‡rŠj>ZÇqÊ²·ÙÂ¡œ–ICŠVÂêVeX–ª…•ÞÚj—à°ÒU2-GÓÀª¥Ã}}È–ßÆ~Ä6¸E+íÕ5¬,¤´aeq·×S©A éˆ’ünKI¤F€¤%Jôûëj‚h „A‘iYª´¹¶
´±6j¼¡†ÊÞˆW…#Þß¤¬Ò¥Hwþ°,`YÚ 3”6Ù¡x½ÔQPf‰‚²@¦(Q½q¶((3FAY k”´ÌQPf‚âH 	u2KJHªÒ4”ÖÙ¨ ˆŒT	£ó%­J¨Ëc±ì¯Dò¬Õl;a€²\AY8Ó”VÙ® Ä³‚@i”õ
Ê2_Ai™ý
JÚÄ–”‹5Õ&”…³aAi”Këu‘¬XPZfÆ‚’¶D2dAY8K”V™² ¤MiI³¬¦Íše5Ç2g¥CÉ­Õˆj“O\#Dö¨S†±²›ÆkÜ_-"²ƒµI‚v•Ö:BVÁ²ÔfPÜ,fé`n•çé4%×™¿Û&›¬AÎ3­ÃöyÏ ´Ê}%¢5Êe	yÐ ´Ì…%mb­s¢A	çEƒÒ 7m0ÙþL˜Quú35š¼yS¹›ÓnÞDá•pfÍÈ•‘žb~àßÔâlÞ8ÝèuÑW¹šŠ¾äðnˆ_À©l§§l£ŸGaÞòž¿ëö]©4µÖ¡=à°W}àò/&ùxÿjçÚXÍ$KÞÌ§aÏÃ“jÕÃ?\G·¶ðaeIv>b¬~#ßææâù³¤ ÁDÇ|ì¶»W%'ì.^:ÚÈò¢èëÆòÒä Âðç'ïúu5]ƒ]Ñ_€ºD±Sˆî)»8gêå˜ |¸u%Lôw³ÕB!o£÷íÆ~òq9"c5jmÊZ›XóÂ—Pqƒ§Q~±væ¹ˆAÕâÕbF{„Úƒµ×ßn¼¼±É"b3c-ÂdíNÀ*ž(˜YËW‡X!‹e÷¥ª+tÍ0hÛå9 ØÕaõ^ä„@ÝW}éìBì2Q…­3§ùpê—f%÷˜¬¾çkÌã§I®1ÑÄÈô…qLáø/1·?SôPÕ=¸ùFªÆ/æÇ£r¶Å„ö›º…²"ÂÙmµ9.Û ûqžöÙ£z`@Ž‘ÅÐØ´4Æ|Ô@0h,EK*yÉzÆ2–f_{8„g€!gôºø3‘‘¼‡	~¹?'AÃ­äëtó*4Ý²ƒU~ñbùl_ûî‚Lì„—88€ÈÎ½%ï@½1'Ù»ÙwÃrö2ôì¡uu•Us±`Æ„$ÎæT[éI2(ö b4eM(q›W@¸LÎ²—å¤b1†„îÇâÇQl54.þSJ;·ˆZG,†ºÈÂ}ð›üëdêâpºqïË¤ÌØìÝSÝ«)àC²ÍÛtn!pnVç0<`ÿU_Â·MÚsC›Mçü±ŸÌÁÈ ë>0êãÃŠeï:Gá˜¾ó‚·ÿ,¤Ù±vIH-$ëØdûB­9ã›&¤óA1É{<ŸHÐ:&4¨!$®š8>J\Ï+ÀuÈÿ Œ?A%ÈmX¥ˆnO¶MÎâE]œP¥¡B#ÚT¤‰]ûû0Yô/H@q¸lÂh…öÐb»/L;B™Ð¥vï¨WâòÊÙHÊäWb[„¸<†£»¥Ö±ù=™¿®¡ÿ
¶36ä™e@VAóc*Á\¤_DC÷ ­Ú5ÎRo<#‘IBKJmÜÓbÿ
¬xÁÕE°þ3jS^pš³+Ú…’@·bÜþŸ›ä*`rùð/`uÞVèÇ2c‘ËÀ4Ú¯h2BÙÍ}ºR»nîg
#Ÿ¨lî[ _ÊñOK°¥¸>Ÿ“1ÚHLN¿`°zwCü‡ªþð×ºôJ-gå(€¿zòËúO=¥uÁßz©…¦þg¿¸Î™ùÔÞ¨Ò™[?3­ó³:ÿðO9Ó9·Q.#/>2‚ÅãV…ÑúÊëÂç à R<"UK|
¬©î‘‘Jî~!…¸Ãp“¼¹ŽÆIøú4û3ÙQd†þš‚Úá\†ˆ¾CØ`±k#[ÏÞÿqš=/¦rxÿð×÷EÙµŸcù"¤zeGãéþ•¡a¸_B¿%ôÊÎô"1dBô•ÙA¹èÿø6¸ózô©Aƒ*îâ£†¿‡ÙkoÅ°Ío *@ñ ,›FtdRAMk¼¢™¦÷3ïªrå[`ð|Í1(µG?U	h‘Ì¡‚vnß¸‰só²¿HÙÌZ;-ëétúAéRö¨±=Ô_¼ÞxC5Ô±ÑÓþ &I=2à¡}ÒWªWocÃbF°÷bÆïfèõEàºÄ?~«!j$h
Þ†jYcX+	×/Åw(ìEÜŸ]·¾G‰ê–aÀÁ€YvKÇ.¹MPõkH…_æ @S­ïùJ‡kø7ÔKc,ß¾¹k°»'¹Ak1O$Wd>+æŽUFnØ’ñ½g³9$êùÖÞ{we`Âg® ‹Rde}"\>>e¿ó²_;»ª¯ž+fŠë¯¿M˜'Å,áÀ*-»nPË&Bs‡"D8‡'ÍuöÓÕ5p.n—ä0å#_âÏLq…èv>o¬ØˆÊéú³ÝŠr
ŸöfLv‹ÿ²[lÇ-/Ö´T:·æ¶™iP®¢™ny&ŒEzU.•0Ü‰†Á‘=»_ÂMž=#'Y0™+ÿþñÝç_­\u²@¶+<Så‚¸‰ôqßÊd?ÊŸ}4ƒ¼AA¡îª8;É‡Ô¨¯Ê¨ûd=»=XÍîîÀæxscàÇÚpŒ¾OÌMgÅ„|ÐÛd4sH¡VáÓ%…ÂO|!…ŽÙ\š¸¹Óó›bJ25zZø'Øì/«!#@…~•›—…ùÄ·nZ€•/w‘ûü«Œˆð«ËÛ¼~™’_¿(ÈÒ–"ÄQÇçO~mKBKyBâ_½m'¡]hßŸŠ“wÇÕ…èE_ß·Vð§Owï:ñ«äîá³ºÉíÃÑÁ
.¡¥häÑ'6²s‚<òµ°Í¶A˜U!BªØª(—ºq¢Æ «ïšbzØRúôÎŒê.EæàÀŽh†>ê;ŸÏêòx^ÖZì±l,<í[Ê~IA°aô­ûø3¸$‡n¢2s¨ïúBˆf„B¯×PxN/È½Ê&Ü¨¬d³:?yˆ|^­#BM8¨¡ƒVX“= wøp4¸þ\©%ÖïJø‡Á«¢Td!Q„vØGÎoý|
±ªl\LgÔâ}Ù‡7ÕˆÀ´Œ8¼#Þ„Ž“r’ý1 âÀr3¹Xõm¤£ 7¡åB-Ðl“Œ+’LÀ»DôÂxÂ³'…€e7‘%8+Â7Ç¬è{‹"˜ì”E®·ã’¢1Ž¸ÇH¼ç”ˆ=¬0ÖÎ>O	…J=9ôi¥$Cn¸—mí’y/uñXi¶„¬$¦“f3dáâáš—Î5±‹Ãø\ãÖvé–}º@eŸk3õ¸”(iÁmEÑ9Ï„›¤ün7µ7iëÚ0€4+é’ª*ž@©¥Òš‰‡V£_¥ìó‰	D'G"Æ=b*NLïqšçË	ÆE ÄdòŠg$oH-éÊú]•žÈã.ýÌirŸ¹ƒ:‘t\OéùE‰¦9§}ŸÞl1J-ð
Á½r˜ÚiLÌzYD´‚Òµ hèe¦MÅ$(;‰è%e ¤-³”ö1kCrÜÎë£Ywc¥7«^Áâ9@tûŒD`3>eé¸ŒÎ£ù¸Zô„Ÿxæ%üÄ {z§MFM£®†WY1þ´™¦ˆ„‹·\À0~»Þzh°šï)5“Î‡ìŽY4wAIöþÉ4ËOaë“§iÙ¿9µŸ
CåS n'Å¿1Rƒ›‡p/f=/À’‘FLWq¥"±AöÖ·ý—"­-°¢Šª2þÈ²ÇÜ7‹ÁÜ¦Dõª©7*ñ;ÌJ…'^Zj«F’m‰¶Q çvw'‰·'íîO"1Ò²yÝð-Šy^=#<bf‡ÙÛ£ù¬}ø+¡”ÕnöÕh|èºGÆ?»~i€ˆ%ô66ˆß~²ZaÚS(M8µ4Èˆé²Ø•,¯4u\eSÂTŠQ¾›ÙZDS×‚GþräU˜·~ÎÖ”þé“Ø†å¿ÙÏ€ÈòmÔˆÌzír¡üz©¬ªLg[šR.ß3Õ¯{yH3‡uóÙ‡ÿmg¯ž?žúý+ª%ëÇï5rJs—±;ø3%r”ú§dN6öë[2s8õ 8È#U³ße›þô¹P8c€A7á‘kv9 N?Ù~öÚPSHEtÑPñ5þ›F#ÁxR::¨°Ú8¨.¾iÛg/©ò k_#pÁÆDŽ);uzBt{ ’m$jo›ÙF¾1s_äCë}x&þiIÒƒv»AÒ_äÃ÷$.–x,*ýèŒeIFK÷Ç÷†HÞöó½uaß|‡ePïÄþP~LÐõú7¿9ÙdØ~©?–Å9•· ÐH!ôH
{¦ŒËOªBýªÆ/«|:c~_Œ	4DÆgxFsÔ×sî§-ê¾ ÀúûA>›M&ðä¸šÝ«Æ§åýx\þy^¼Ó¿ªÖ¤®NËa±ú›ëÝLŒrWÌBLâ5%
tà‡»T…ÁžÐÁ“'"›EYä{Ç§²›uG»Ù”f_Ífäc‚Á''ÅtJc	u]ÕJ¶ÞWeÿ÷ÈÄwiìSŽ3.£Œþ÷ûC6
+ò\ÄŸ±9‹qê`#_t'ƒj\¨1ÈXó3ù€ö	–#å´Øƒ¾~¯ƒš4ðøû÷ØE+¬o|sXŸ˜¯ðt÷_Ãâ¬ÎG?Ì=-OrŠiûY>½Ÿp66ãŸüÆ¦J=_ùè{kðPcàÃ|Ëmb…[0ŠÌÆÃHþ«zH fÝ•ÉäáuUÖ«å“òïŠK¼Î{§Õaã=)·fh‹È[½auÖí¨ ÀA² ²Ù¾ mÏkš­CuÖëH¶¢O‰íåY}iô@Z!è@=¤]˜ôüF]Ùû¾f¡6ÀC:?ÏËYvZÌNÝÎ:™ö:ÄYé‹ËÎªÆ›GÅlP‘Eê<{úâ¥vE2 »‹ ê®ÁÆ!¯ì¬ 4ú%áR)ŸÐL,€ë?O«±ÖÀµú¥ìf|ñô‡[öòôÒ8ûIëÇ#ßÈ<c#£»X#ó\#B[h½ÖµþƒÉ¬Ï mžÐFÅð•ÐŽ¹ž¯åÉîÚ]±O,‰X£ÀK- E5ù®zhx‹×íqR¥ûÕ¤”K!;s²{‰t\Ñ=›Iô[Ï ¥è6CQÿÕøÝ¸:gŒ$ªoåH¯³bHPÌ
ì†·vw0ˆYF¥Mßë·ª%†üA “!¯uín16¿Î:¾Âù!OŽìDâ4™ŒxEí§kð­ÁëiAHõàeQVA|!‚üHhò‹¡óÝÛ¢MÔüZ™°ZÚ½ÞCêƒ.ø†çS£‘9£¸Z+¯ô'©ÍL‹³yIS·ëã±z«ÌÆ¨xF	8á’Z{÷Üço¸iRÊOûïµÆŠ_‘Q©úåô	isøtRŒWY†ùÛX%•0†WäbgÊ«ZÎþÈ‚Å»	÷‡”2lÁŸ«¿áÈ.aÏ£ºpæÉao>DfùúÍA÷õ¬¥{*˜†Ñ˜ö‡Øúzö„,UÖ‡üsÀƒUiÐ «#Á´zÜhØOò‰
ï ·§¿0Z¤0eÍr8“'"‡›	HWï‹ìe~¼›KÒßû)Èúp5ù>Ÿ5©júÕ˜rZ‹T¢9¿ŒÞ;Ð\Nå;Õ ýIšbÏ+hœïÑi‡#¯gãÁ{"A?GÆíóGùÓìô$¯û´mh…4Éè˜Îd1µ{§¬þ“bTuuBnyT×ùeï”ˆz‚Ì“#kö¢˜uAHff×Öï):±"ìã¾«ÍÇ+>C¬0gV+½)™>ãA×«Ùkhï\¶}áN˜[ä®?¼ÿ#`åT`Ž˜4ˆÍ„K3½©ÜßeÇ–Ì]ÆQŸªÎAÉWçd,P‹Z ð4½YE_0
“ï–Ó{Â”øEQ¿§µç=igL¾ÒØ¸cJešNFv®l+;„Ò‘³‚ûHµýTØ¹™_:'?Îãøùˆ5àš1št¨ïfÐÅªÓG|ÙÉßNOÉZË²‰IdŸFh¡õmOì/™‰C¬úïÝ64h7ã† â€0ål@ñ¾Tk*6SÑ¸“Ú"Dt*2"’g èŠá€KNûdQF%ärP;…È·/ºŸ_Ò@Î“øYR;ÑàKuöŽG3qÊ6ô3M³Ÿ¾“oúâŠZÕÒQwÑÏ²¯³Í¡Ýõ|¾¢÷Þ/OO_–"þûz¥Ó%	­éãSÏí&8Lžä³AïtX™O6¼žuaTdpwä¿¶n¯˜ø/ÛØ£X¿A/ýÞ’õ¥8õ,q- L(¹eÀŠ¸ó`¤øUG®ð8cŽl~6ÐDê°I¿:ØÏ6wÔã*y{X¼/†pÛA¨ÃÙ‡
¡ÉéÐ„úEµÙäÛçÁó1Í>…W£F¤äCrbÕžŸ1›ººšR#®¬¤?¥®’þºkØ•dÒ÷x‹êÝfóZ?ùêSÿ&aæGäjgÇç})¦ZÕ ¯FfË^hóåäŒùïÈœùWI³ÞN˜5_ÃÔµFf|Y‡Õ92ãî*µ	³ßr¾ìgdºì#ïl­i©IQ³SYGŸ’šù˜¨|åC1‘ÈZ·OÞ4ì“õy8³žˆü‹kE<½ÿ%ñ”Â÷Ëš0‘ŒÑn‘ž–Í—Z%Åa™_ÑØ)R©ÍJ¥!Ê^Z>2];Ä4	¬ÓûÕI·ÿQøÞÓÇÜ{ùèé/zž<{þàÅÑ‹Ÿž=¿÷àÑó£på´¢ë~b¶«zW‹Ì-íf»ÔC«¨ “j£IQxp]k·ÃçHþÅ#‡ÜRÌZöw	ë¼Tx/kÃY?Ë+Y½æí‘3¾ÐÔâç|=ã30•ñ=\‰XÔ#·S¨0’}:‚a7ŸžäÒ[Gdn1+)¹Z×$:ÆCÇ“ŸQáÕªæt-ÐFˆ1š.‚É²ì@m»|ŠféÒj8­sII6o¨-¬öõéxE;-ÈªÞ2/ybQs³ô²ÿJ›ŸV¦ 3«8ÝºÙ¢	Á'K—Îl‚|†Tw:~ØO0LêF°¹è‚-¼–ó¥Ö™DÃDÎSGó¡XYëS>ó…	'ó™
;6Rš(…à{,!÷óéà¸"Ç]ÐÝÖ`V|Lp»Ov¶Ü™`{Ìî´ŒÞMJ°m( "ùÚÕñÐ—ìï‹q	¹ü¬¯u_0^ÕÝÕ;Þ£Ý<I­m?†Lèïé^>>)†‹ÌG4èä‡¼béÛwÃs¨±F<]ÑÍðtNHwJ'îfê@ÝPÛÏjFÕ[5N+‡Zÿ®®Æ)Ú6Ïj[í[ìÿEþ¾Pl¿ØÍžùÉ¬:¤)g{xùä1ý5,`khìª Oyøè~qšZaò&¸_æ,Ž`ùÏ.ê¼®I­—ô~Å%¾,T5¢ŒQ!ŒõÖ"Û££ÄTdÁÑõð€½zw‡ú/ê—¢Çfõ'ùå°ÊûTD Õ…ŒÀr"‹ùÂi²ÛgM½%ä~™’S9Ó¬¢½ÂjÂmÛ)½|5«‰ç¡:Ïý½"Ÿ`-£¼têÒ‡è×<e¤S?Çêç%‘¢ìì)öý	ÏÇk~ÏžbßËñ»'ùdj×ÏÑ>ôMåt¥¿Äj+þoWUoÐ^‰8ætFž¡}˜Ò²ÕþÒ“ù°@B_`µ\ùJ…h–÷òT$7ä®—fæÖÜ5Ê~£rÿ5ß®LIåQò]Ì4GL¾€}A—€ eâ¼FÊéý9»\.„(?%#”t‰Ëóò¨‚Kã”d‰a ¯µ€è<£-ètÌùöJ“ÄÁœµá!G˜?~økV\€fIH¹áˆ
{‘ƒZ=£‘/è œ“m` æ‡êüÑX“Q,hÇä5i{å¨Djj]£
/Žúñ4¤/v¯ò9ü'žc­1Â±Vk…Ã¹ºKgÐW/ÖP{”eoŸ‚‘ÜÁWdû–Y	éiøIp™ËÇäÈŸ+ ÐÅU«þÕ•Ž€×,"k¡†-’Ó&r¸ÐƒFúEï­i… m•ôÇ†"ÌKç±¿ý­Ád©-<4ÍŒì@ý\4˜ž‘÷Ñ§lÚ[2,1‡Ûu¦´
ƒ5 qaTƒC¼}D/;J€ÄÞñŒ½õãƒÖ ñ™au±‰­òIX Ò~ã›h¥Î¾/€&Ù=$Çù3öC¯ïŒ3ÉÑxD»¾¢ôüéã/zß?xñòéóŸî=}òàù½GGÕ_nºãheïö ]×˜CVÊéØÀð†¾KÝ9Rï¿4>­L‰×ú’z;üiü5\§jÉ‘†»_“}c‹ÆˆÛ–ÚÅØ¹_‘³ÕõÿP„Tœ¢û=a9ä,·òõŸÆ?~øëjö5ôÉæJûûúÖŸÆ¯ÏCU…ÕæG6{ï«+…kèåýiþ¾ªW5Ê¡Ül4÷î|m9Ü]o{vè+èÛæ-–ŒlfgÑèv^pÝ­!=DzTëG	Œ±‚ð¾ñ"âtj9k Zæ¡Ë\[õ·c‡¦«ù¬¤:¿ÕÑ8M°ñæý>&'Õ›5$%†bz®9bH–ÉÔ€:ÝŒXóE^ù"¯|‘Wdù"¯|‘W¾È+_ä•_«¼¢D¸¼"Õºu´fÍ_šæÏÂÞ–Â{ÿÎn)–¤
X>0È÷ŠZ‘^k
ðéýýóG/¨—åÿÎ5×þSæ„Ç:~éÏÆ}l¡µûeVaYq—ã~uÞ£:õ¨Û¹_L‹Ÿ	^]œ!@2ˆc¢ïÃÎŠ®àˆB°›Z`hëê¬]Œª÷e?ïé«ZnC¤Øâ=ü!Í ²rIþ ú:½ËÀò#+!aâ[
éÂñÍHÆ4Mg«S[«õÝ|øÎ^1k\v#†±é¦%¿´ÖWÎî­4»•ñ5'ÒøpDE1S‚×dÃ#öœÈ7_]yGr-Ó2};P™O¥4Ì)}8ILõ©Û>Å†ZuM(ûÀýÝa˜b9(™CúÝï\"¤åíWWúÇ8(<?üØƒ Ù&ÇGo½bµf©Û WÇ|ÿNážš ýˆ `žAïbD)¸«#èƒêv°Ÿ¹fì}u¹Œ¦¦øÂÎH:¸±kq=!PãÞÏþÈž*“ ñÎà×ôíÂR|ôR^RÂânQ¼íˆ×Fcócí"ÒÀv	ßÒ‹Gùœ^*~ø§Š¿ãwŒâõwü^Þ±ÛD³Ù{ü‘Îš™¥ï_h·x–‘ÙŽ¼¤ûy1Ï1Ûå6u®a”ñYçq9~—ÑJö­¸¯Ä>cWvê;úÛúP^¾eâþ®â5Ìëq³–ôV—~Ý˜¹ÕÏU9îŽ‹ë9±§¶¾¬\œÃ®ÂÝÕL0éOÒIœíw7<‰Ý ÍX°e¸ðBU –Ò0¯Ð#5ÀïéaïõÆE¿oÁCEÖÙsÚñÃº±ñSqÉâGb2†ÓˆId¥É÷9¸
wëêœ“UPÑ¼+.§ÊÚ‰Z!ÜOÎÿ® ÆÛO&ôŠÖ‚v|'6òè5|†ÕO!âsCæ£Y£»ïèˆÞ!7š¤mó©©±äQ€®ì“I§¯Åï7TF€d…tµ6¿ñ),ø·²¶Æ,´tÛ<ÔÍWþ…ÀÊëÉ¬û>"²šú-ò—e‹ô{g¹†ÜSˆTâ>Ò¸—hÏÜ¤u˜êO3T-ŒV²)‡–vcjFžý·ª¡AJ“/mŒò™]ÑèJkeœk@´5úw´ÑµIÊõ)âÓõ/#ÿ‚¬_Ž©l°Ÿ)"ÀØ¯”ÝÌ>Õl"¸mÒŠz&¨Á°w$4nGðRTÞ	0Ü9Ixƒ¼þI}r?Âø‹ELÞBY‘|¸JàSÔ4ŒÚŒÆ:Æöà•VlaüôºaB‹MÄèñûÌPŒ¯4›4½+1XÁ¦Ÿçç‹ãhÌ]cÎò½/4YÀûÄ¡ÜßŒúiI@4DŒÙÇàj-Zì(½édX’cÁjÇïÅºuÁ‡|eùÍZ8~“.±2¹<³Rä(Á±€.;!{t·gÂhQxÐ±˜e¦ih#pv€F¸¥Z ÃÃQ‰¥¼iã´°š–’ê'{¬¹Zuó©²¨L„8»@šÍ%Ú[]Ð gÝõ?Ý_?[@à=?o
	ü ¥È4ãl58nê‰.2=ƒÑS+7ý,³2M™™<ÅÑÖ…¨ü^4XZaLŠN‚¡mi]By~>Ä‘žÓÁLžšÒBS`¢ŽžÐƒa4š	Ë„5¥[ë$KggØºØ7+îES–8BÛáÉí£«ÁjPX–¯ò\k\æOe)œ-u>_ÍtcâäÒŒp“ûc}Þ¡0ÔMÇ	×þÖzAÕC)‘»ì]LbÃ…ieoÏeÅÖ0“,¤«'ýsEã ã³1õ›ðfú®œLì\Ì“þX%îB“$´Ó6Ù¥5=oÓÁ
&÷ƒ©®•cKÙK·Ž1=€õ/´HÒ…#éòiW{gµnÑ~ìÿB%´7û0/†CÚôGa®ÀE¯ 2±Ö—¿qÿB,MÞ~u%zÒ´¿ì Ó-PŸóEfá(ÞÊ×YyF(|Ö{KqóZ3#iyeÁ»®S¿š²Ëp±ó…y½#Ã¼¢Ù€ì„NzŽ-@lz&¡m#¬¬]o²¶í«©§áÀãdn99M÷¾›—Ã>!‰[Ù”p„ý«­Û×f¤Q'.¥Ãwo°åD>Þ2âzj1{¿Eòª
•d&U’fûëƒ-«Ç‰›ÇUF‘Tí^øÅ4ÜYO Ÿº„› ï?üó¸¬ìN'0Ø?[æ‰Š×32MÖ6õ¸©£Ú‰AŒGpµ2aŒD¤";ºi$ûTÇN\fÄiE’.©8JB¡Ezu¾)¡FsÜŽÌÂX5áÈ¯¢l³X²‘ÜaÎ´gålH‚”âÊ=2Ð©Ù¥Õõq~YÍgßC¶6ï^Û{ñP±mŒ†˜úèF{ýì1ãY09Öh©\:ˆ¬\$%hÐFÃøL·ó˜Õs›Ï[¨ÍÜLhÈå‹µ;7wI,§H6HÀÏ†ó©à8.üi°zjXÄåÆ¯G×È"¯"ƒ˜YÈÑØÜ¹X ÚtAäf¦©ß{5#¦ Ò?â’ÀÏâtÃ™½ëò““b2Ûïô.†Ó‹Õþc¢¢¹ë7€~JÓ”ý~a¥ØµÄ'²~pãè÷ð!$GÓý-¶°Z,öÈÊû~u>NYW6Cl]]Ä6H™\¼½Ì³ç%œþj-ƒ*[ˆð8Nüy]TuÖÇ—NÙeS2$c—‡S4èu€Eu&Ç„8Q2e‹#{=Ä$…1Ùƒ©8Vn£8°+-FÐ0¯Ú•ßÓQÉ‘F¶5EN‡u}c±.úZÿ¿ÿùßþ+ãW,Dƒµ…wPa9kC#aÞìÒCpÙèà>íUûïÿ÷?þíA'ÅÌ>ÞÂiM?ÕåÓ†ø)/"#ÃÿþÿGúGäÌæˆlDiÍ<Íº4T`>]q	õ•5TNš '1wÍÑô„A`L„‰môì4¾’Ù"­=“yº£7ÒKØØz%r(W†ÎQTŽÁÌd{žO÷!xÅÍà¼+>! 9äÜ8¦;¸nŽÕ9å(„/Çýò¬R(¯~»µ–ƒöÖQÉ’AX(t!¤Ü	HàÓì©>ÉyEvlÉ*]”?ƒ²ã +&Ž!IhùÑÆÊ@«Î Ñ\´ÙHWïa½ÔÅvSaï~~¹8?žVÃ9dm'H9«&k›ë[[R:’KúÀ<ÛÈ …H¿€<@ëv›zf¨(Vgd…éõ5$‰®ÕœZ«öz=»žJÅÏ³NR(#ø¾/p¼‰”†dÝ²I-${=±/Ÿ’qÎ=™Owáâv»ú!‚>Bt²a9.ÖÆpñ‹ÿÁ#Žî,’x3õwÕÏ4Y0–*-˜$³Téz;1Ù—Ö’ÝõÙ#À¥í1+uW‡Ä1EBèfQB±E«ÃOê­íV¸"Ø…Ž6þ#Éž*šd›Ï—Ç< ñþöÖÙ»h%Íâð@ý\Ý0$< ¿¤$>iOx ÿL®lZöÐŸ" ¯ÂL(ÞD2a}›Áº±_Ê®@âH¦m$cÇç¼Gòô=BƒÀ¿“«°€ô?É•x`¿ößÏ}E8Pyß¿6b¼¦¡®‘ç×Š´WfÚ5f€8÷fý}Ð´žók	ÝkOþÂ9žˆÐ77=äçƒ·Ê>k9rˆ/8Q±j}–h[Åå‘+'CÃÜiæN%æN}˜‹æÿubîÃû?.eeTè4\•ù·~µHjçjF]ÁÜ_QXúËGeYxƒ°!ë’
å
×Ÿ˜j’6Ã:‡n™çÐÛÙðLûy—KÁï gÓ%ébHWk Q
êáì³qØ,Ê¹ëU˜ŠlÔ¸ºbbHƒˆmÒÈVßQ:3*úåÜµS‚Â2¿;÷
j8“¤Ž•Ö0”Îo†åJ†fwQé#½Hö÷›A‚®ò×væOËŽ Æ—Q>DêxA¤žÄUl3ÂvÛ’ú&d}0?ÔZ±ï#h‡Å¨¨óaŸn73,O¦{¥¦@É¤k±àºßx0”_u¨¾qwîI}~“ •	r VWß||Ðzo‘>9ØŠüRMpVh¶~”]âPEÙT¬†¾ïãƒVËv±0p¿ð´¨º³)s³n<¶ó:yiNÀµ¾–Ð†1+Å~ø´¿¡þF ½ãÅTÁÏƒ„ ’\ëiO0K\c£ò‰kýe– *º¡ÝúÝ›»2ÝkvªÕ½¸³aÝÀàf ÏóÞ Â«|†-@ÏTã7{>°Ò³!Ü ½whOÀòâ™ÑLÖÕ8{–‹¡f~I¿ñG3Ãm…\,0Sp:™8m^câÅt´Kÿ®«ó l@Éñv–Ë ýiÞ/]–ƒoß‘™4r´}¡ELÛÍ ùx5>;[#KÉ¿édw­¹µ()i°Z7 XÏUÉ ¸ÊSÊH˜kÈ@Ï×òù¬’à,Æ®)Væñê€â7ŠbÅ5ÂÃ¥aX¯ëC¸*o³·“IÁÄ§É³, w6,Á+sÅ¿#‰3.lß/¦£¼Ëz•‚ìSÌWfIµcÆAy[¥<rH¨Ñ'Lš1Ÿbš—Œikâ×€‘ÎÓ »GŽnÓÐembº,ú7BgñõMé'ø’¤PÏ•k›rþç9Y
Û0›UggÃÂ¢q×8‹¢Ù:J”Z‘%±$cýˆÃþ®Æ•³¥ŸTŸuÜ¯²+$_á5^õõ¦ºC8‚„Ç%ÂücÄ/	
sš&XøÏš`¤C–8Éq^ÒÚª‹£áP/ˆøi4Þ+Èþ¹ìvIn$!V® £NYÙDAÇ~ÚæhÜ(Ë¢Ç`ÐU´Nf…b¥óÉnY³ÕŽŽÜ3vÔy{±áÕu~Ùƒ¬Å]ádÿ2Z4>ž9ò7Í†ë<»^=»Rjì5ëV‘»÷¾‚\!{”K\Î·Æ§%Š‡ð£¿IˆšýZ.#„@ZW¸+ä[I
Y÷+”ä¬¼uïšPÓQõÍ%ÓK§á3þ–y›ÄŽüöE’½TqQ^vÐhJÂ¹h*h]QÏxLõ³b&užÔâŸŽÂ­i%åµÁƒîzóÈÆ‚‰QÏ]VtýÒj«„Û˜–É<
Øâ?—^4wÄñíŒt0É¤4N2mA<8®ÀxÕuÝúê!ÌŠ²†—šÏ@P™Øs~$"È‘0Ñ>'ïŽ«^dd„±6EUì­ Í½ÁÎ{‡}ßÎþBë9Àf¸Õ¶*ŒŸ‹¡ùÁC¿(úûWjð!CÑ,¼r€(,MŒ_Š‚3¢`”½[LT$fdÙ‡¬ ìH” Oâud„aº	Udõ&<#ï;„áŠ¢{60Úa1^Ì:þœ ò€üc¹3{:A¸]”+7³£ÑZòÑYs‚R
EmÙ5Ø³ÛÙZ]ž¨«†cDS^ 82ÓÃSË¦Ç^ê	O4ÏÌ]ƒ8Â‚/HÕ¸®2™‰SNö`Ä 
Q[K£Ai6Ô/û5ö`;6F÷u%hf«,yƒüÉ–—-@AYuÆÒ×†G¥Ëûõò/cH¿Ù›Îòz:î9Qko°í×¹ºÁyÓ_³%ð;¦t@DŠªž‚KÎÝ@×Š>C*¾Áv`ô¡ãñ&Ùe„V½[ó³YÚ†Wg¤JL{¤JÂYZ/nÌ\²tjEB€Ø%@õ¡¶R¶Û™­ÜÔŒ¦4|ª„V¬ bËïth}íÕjßÜäÊêfÄY¢9©vð¶£/Ü¹›Ú¿ÅA mažîÙ¹ô<r^çz•*¡^®yŸÖ
hÌSHfø7äúz}­øv†$— SsæÂ”ÖÀR,¡|¿5Ö)…Y]`Pžtà¡a	Ou]°ø,ÚAI:œ¥Fìµ±´±ˆ;±ÈPºž±üyï–[N;+i“À.YîØRlBeÇn.sî!Ví»ÚÕ›Wé[R<mUÑ;4í'´yCan&¢ö1XVèJižR ”Èr¢ôORÀoÀÐ­Td¯eJÇÖ;>‹ßCÀŽp½{Ôƒ3½k(j å	áï ¶F˜¢¸‹ÌLk™úu\gÝ+]‹x?¿¤È•ë>¦#Öz‹ Ò¨fÐ1@ÙD CmÌ<ã¶ø’u˜[Q²ÇDÜ¨ã«†yì¨£.äåñ:,ù½@µ!Ž¸*fù÷ÿñ¿þãßþqµra6,rp?X5ëE@‹tÇ1Î+WÃN2Óô›ì¨’p&¤2HÆG–¤8¸`	7òÚw¼wYrnSw”ÆvÓF@Ê¸Çhgié»º,N©ÆK'pã=ˆ\’DTüËöˆe1„$Äi¿æVä?ÔP{+¾Ê˜C`¤e¨YÂM.sÝI[Ïh6ée¬º`¦W§ôz‘6ÜÕ“®\Ç—+º`²W˜ü6Í«3
Î!oñ8Šc‰#Ûþ†°j¹x%0+úY¦p/á[/vfZ9»$¬>¦möÞ[£O‘¡x±][Ñˆ*‰ö—°3’öÆï–¼4ÄfSçMˆ8ÅÝåáòÞ+šmqúÈi£•ê5Jcó¼rs.OjÐ.¿Ùˆ;²ZP{D† œ¸sL“&î‘©ÕDìî"sN`,q9àæqéI^—…JFíz>>!u;¿h:©TÌú“ž<+Cˆ°´ió<W‹ÎüJKnüñ$p¦ØUQ"«\œM6•ðÕZD†&2HkPþåDü+-Oõ—¥ö·õR‹dà”©¥NÐŽ!)+:~¼FÐãÇ‘­N{”	üK„u}G#÷g´Ù4={jÄ5âÞôv&óvA²‰.¸ðiwŒÙ(¿X¬mÝÎàötX“:õáI: yð€‡—ÞÀ3ÖH£š|VX˜šqÙæàc‹óÇg"ÎðÎÆú'ò°¥˜å/Àßð6K5D/„–vD„or
Ñs‚@;€Añ£•HÒ’6¯¤VRKiç'7hÝJäDÒŽþ„¨Oš–i+#ô!rD¥÷[¡&%‰)&ERÆ(}ëOuqºo4^àj¿óÓñ0¿ãa]÷;ãªšãb“®Šºö›1²’¤Oq2ŠˆpZv$-ëîÍÄ#nB‹4‚¹{ÃÙþíûau\Ä<Ç´ïéî‚eJáÑy{aL¦à\*~Ñ‹zB/_6#»döÀöÈõà‚ÌaœivÕ†8F—ê¦,lâ10K3.³Ëªñ÷€$dÃ2ßqvMì­ê»ŒgDò/Ž–›çË‡ž>8ß÷ÈûyíÏšd|Ná{Á:;¢JÂ¸6só®¿ç…c‡ym­ëþšíÆýÍÕoúiY.Z–†Ký¾ rë<:Ë‡‚PÌ(¸8•Â¤¬%„;ÏíÍEÞG6«I¡¹¦¤ÏëÍÍ–çÅR×·}¢¥iŽy›ùL%KB©)<­V˜_µ/iñ©Ÿîì­Ï©Óê° tÙº-·Yzª{ÒÌ=²"yÓ6dÎêfÕW'Š<ç»8½*Þø=:uÜè %øW`x#äy óº›÷fÇUÿRï”¬A¿µËŒÿaÛ¤áúïFþP–åã¨Újãç%àëÈ T{·AÔå‘Ž.ÙWÇ	Pq\o„¨£"²DšÔD-YªÉÞ¬’ Ì“TÆªís1äÎ…¾Œ21]PØí•TçCV¹ ²ÒÄ‘•fîˆ¬´rJU}®‰IÕ³õ`ŒYK²ñsäÅ<H}YiçùÈJ+ÿGVÒ¡ö…d%†t™âÉJÄ)#¦o
i‡šª‚½n`Â,‘æDò97K3»¾à7Éænèœõ¶²2S÷Šq5c¢¹YÚŒ"JÆf.°²ã$¥r#q(rLÃ¸SÄ"'„ršÆM.¶ßõ:ÆNhœ"Ë”<Í†•Ön°¢6sZIjs1¯XsdÉ¾‰­N²;¦¬6ã$YQ¢†I©;'ÅwV”…·PÔŒw†Yù[GRknÀÙÐ4mó6Üºí<ÜØOÀŒeøºÑa.Ûß-0¸†>obxKò{A­ï›Õ2üß ,ËJ+?81¡¥øÂA‰­$Ñ¥½_”d±&Ý?Ž6n´ðÜ2rwªx“æë–:¿˜“ì÷F;¼!áfÙ>pÉä³‰7”%0bæ—r ¾s	ßF¼ë¢-,ÕÒzY^x´×D{ë_¨’æx“®ß„ƒ"ÙBq¯Ã‚zk	&®g‘Cý)ôâXc/RÜW ¹!©7Ýy–ìàÎ£Œ–“xÅÍAÏ2Ñ^|ÓIËª*‰ú)Ëî¥·èÊ|2´qs°CV:=¤ã	¼žÉ‹ŽÏÃí|‘¦®)ž5Î55ÚÀºX‚e->  ÏÇå€ü&Ú:ƒðíHNñí¸47¼1Ê©¶Ö–ÓÂÛ¯tûúÕÌ	 ‹Öÿ(6ÚMWÜ½ýmŠZü~_l‹È*%„žj|jQ+!V0ñˆõaó°áYØŒÝ­ÆÆÎ|;ºMN¸J”ÔÙ&A	¶b	Ã>ÂºÅïÛÚ…„k®Ù¥×Dq½å‡†KXr#<Üg³ÞÍÃÄù€¾äPq	7ÃÅý   ÿÿì}ÛnÜH²àû|Ev¡wPê–XºØnwµdY’{tŽli$¹g>†M)‰îªb5É’­Ñê3,v±`ƒ9À<öå¼êOöö6"oÌ$3“É’dÉÝ&º­b2ï—›™òk z³Ž>f_ó†y†*Pq§¦ùÖ£ªoz²)NEùM|Pâïö¾!/ÂIHÐHÄf%?%ñÅQt5Hï
Tcôb%+›JÃ"ZÄš¦.¤Ž¯cá3ý£¦‡ƒ4†túGMWòÛÑš®ÍÊz5o:f—ÿ˜SêØ3ëdií¢š¢æVÎ‰kê¡±Ìc™g)ÁÉI—**…ùÙ'iV4Í¸”÷çÕy·8eÑ½ÒSßàØbN~œ&QL6Â,Ê¢“øÄ»«ò©ÖwŸIÆxO&IuƒÃzÈäåÒMSÅwðwºþ¸ÃËªæ{kyñš¡“O8td$<§ÂÝN<:Ê £óŸýHãz`¾ÕÞéCëÆŠ•YÁ‹pc»ëqèˆirõ\¶Z!QBcê°Wë0@ó1x {¿Lc“Ý€i`r§FCæá(cƒ!y
ã#)9Ž§!»GˆBÂ4(ën4fsyÑ¬Ãgy¿| jqÝDénÞH²Á0þ$€Z†¯sB*Ck§ëE<6ÚœR•Ùi	ªß¹@ÕÞCBÆ1ú#»úk–„RCH:Iri	Ä,Õ[ÐY¢å]8iÕ4å•ì=LÚ¿&°äHárkg'Wÿ>†¥¼>dÊÉi	—K+€™NÉ(LòÀ"{]ý½H!‡Î¤ Á»MPŽ‡—ƒ¼&tÖ*\ÅN’$=&ÌU_ç€àg}nãfLDX-c7ÛhŒ1Mtíú&Ò]Ñuð<2;ÚGåé«d	]¼uîöPÂXakëV÷3ï$®ÛÐ¥Ã´ "­µÍ`9ï›½
Ð6À­Yz@CË‰Ø(1¿Ö¨íb»ðä	L*ü›»jŒdgÀÑ³õ\øL€OZu‹	†—¸ëu” 8¾–ñe<>ŽBq£Î3YO«jDœ.Â¿õà¢5ä`«WûÜd¸EnÆt‹8Œ·È½2ß".8ªIã*›±©¬b $ýO¤¤û|ó§¹¶q?Ý¼uI<ÓÃi’ñT­$›ñ ÍàX™ZÍœlÅå±¨G˜½X»
ZÜ¹c_LQ„ËZ´}lV_qÕh‹Ü˜ÙÇ\6zc¨ØÃ Ÿër•5Dáy^),5d~°;;c…™øf¯ª×H¦'þ	=¯…ãs¯`b_ñsÂ°¬³ÐqI¯‡1ö·ˆwÞ÷	¶êÊŒðúƒ6É8Ê›l„xÝ0‚‰Tk ß€“Åë³75cˆ/aõ2|Ùå•¸¨À×vçæ|g˜ç)µÆŒ±Z¹t;“báÙ~ÇÑËKØ4âã2"ÄÇËeÇûY^Ã•Ñ®¯Ú²V®zia}•”šMm¼ô9ZZÛÔÇ¡j¤ƒ+ûx‡ÂgãåÞ?÷ýÍn<G×xcðº%¯d@ª '«ŠßvÕå=:[š(¾“†'F.úæ1œ’êO+§ïµQ§ð’Ëg‘¤Ê“6’ðÆêfö¼NçÞC3Î©@s´ÓÁgÝ!Ú’¿“€öš‡ŠºG^RÞÚyå¶©•*j<ôÛÜú˜^Ó`ZŸAú©¸ù¢Fm(ZUƒ®;lzë‹ásˆ:9‡Qyy;kÒä¹­ÍÖÎ•"{š*Î¼iMN}µ½œ£Ž=ýÒzúÄ‡ûôÛó6ªcÀšW@³§âUÐæ5pÅÓlÑP'~ÃôÝ÷Í¾þXmŸ;´A÷T5'½ãy”'Jª83Èbø­w¤ü,ã¿kÉÔ^à‰û&L¼‰Œ†¶úïTºy“MŒŸ^ñmŒV¦bþ(´µ¹˜Ó¨–¡É¥¶cPÌßf¬­Õ˜ÇÇ{ÛŽµ³»¾ýX6Ô“Ý4X‘Ñëa4Ö†í¼+üÜF[šVáKÕ§¸ö±¦ñÒÇÄ§N&>º^¦×Â3ÝÍW“ˆŠ¼P†Ë58ç5³v(hé°YEæðRž%—j¾›SyMW”“…”éîÃq2BúN^üý8w˜TŸ
ø•Yº¬óÿþ×ÿþŸ²R·l?`šó³;éàöÁÎìP@W?®C›Ô§ùÄ &'æF íÿþÿ*ªüMÂ™îÜàöaÍÃW7éîÁæÛú¡ŸÄÝÐmŸŒÓì³„7/?r³Û¶ð²­í[ði´qÁg;–dñÚÞÒƒ=Æp† È6ÒÑd¾­¼øÝ–æ3´Œ'˜Ý€˜ÞnÛuM6V+‹‡Y-GS¶Ó¿k¯º]ÂËµ»vÑaZ4qÚ#¤jfj’0ÉÒãd?²t³LëÑ(“aŽÎ+f´M­IÚ¢ÒÔUX£ê¨ŽÒ8©ãädíBþÔM9Sh-8èýÛz” ´ÃLmÁzc@õIi)³fƒ8ÉÂÊR7mzesLEV×–ßƒb åå^$e­UBí|“à^2†¾,,’¿ GÔèîÏUÔd2üŒÌGð7ÊÒ	^¬duµ’ÕQŠˆ"€–+°™ŒaÖÂáÚÅ…ˆÎÔ'‹ó$Ç«xø|ÿ°Žà8mÓÊ,É2KõñÇ¤hÕB“æ)×0…_\	ÐQ«šÅÛyýýâÙé¢;§ÔiV±¾ž2ªKóZWDe¼DÝa¾3¤õE¬;zøãx§tÐ=î]‘@Ä0©„´S]Ä½‰˜Wˆwe—‡Ã<6bV»|ÑDë-•²þ,´ÛÍTÉF…Ì!r¬º“<ª6“tÅÍ†î%ÑZ‡ß†?‡æÙ<˜p1Žú <3ÞHV W˜=ôœ§VFeËF£2µ.«zri[œq‰(VÉwƒXz…±’W{´ykçÜªÇ´¿¨§`çš¢ø8œ‹ŸÂá€Nß¦OÔf²ø—i’Å‘5ƒ!ÇG±+úÍüeÝ…ð²ÑŸp:-¨óU×±ÅÂÙ¹"
Ü8 :Ï-Â ªÍ
nõ¢	ÐôøgkÅÅ`‘ýßƒÿ\ÎY?GØ°Ç!«ÓãZ8«¦C:ò³ØÅªíj˜mÐTvC-³³n [MUxVø­»ªtx§¼&TJöïFÀÓ>õ«é9drF‡Üé<¡–èA°Úc_½‹+ré'åïÖÕhZÜOàMêM·ï‘_>‘?[W¢ížhª¦ÊV{@?â!½GÛÌNY§o`GjŽªg¦(šð_éŽäR­¡–:p‚ÿ¶.Êœ¬?¡Z~–¥ã¿Ä'ìï¯j”±žn‘Å*½ÏL¨<ükìÖÖÇ>ÙŠ¦|ÛÏ“ŸÂ,~ïhþ×Ír}n'@-’ØHydûq1×‡RÅYë¬`êåïõËÑðÆàd}–Þ"HPŸ¨v``Â³†Lnˆiðºú|Aá{&{0ÂA2	‡¤+	Ü"„‡Å³®¿(o%ÆYÜx,Öp@9²F4ËÚG—1Þä¥~»mˆRà}hÝ¿>©3Tõ¹Àðç¢7ÅëÝ?QÙõi|õo·y ~“g¦ÒÂïò¯
¦îf½ŸQ¿Ñ·¸ØÌ1õ¬KÍÝZYèë‹Þ¨¦ÇmÞÜÐf–´58$ÿú×+ØIÆ?“qŠ~sg½Vñ)X‘Ÿ±‰YJ”÷”RÅ$ï÷z'iœ{#(Ù‚à×%¦ºC€Îú ÆÔÀOWGÛÚÛ¤<¸ú´½ë€­ %üäXæW8nlf©ìVÀ‰›eg„ªp“útgÔ¯n<ßüÉ26TUqrc<÷¦{(v]!ýtË®n;œÞÔŽfŠïn¥‚êÁ«Ý.,-¢ñØm_MÉUö¢ÝâÆÊq\e—YŠ«…œß7SÏpè…áŒc»mDóÔÅ0É‹çiÆ–5@™€F÷ b(Ìà?˜&Ñ¥€öæVÇ†LˆÛ.lg/šl`§LG¹1è4Èãì,‰`óvätk¾ÏEú
Ýn„yÜm0Œt°4/“Ý1€ûV°ŽÂ£<Na OF8¶éda©·L¨µ Ý(ç4Á;y-ˆÔc‡n¿‹š;>ÕÝöš:Y}÷â#6ÝW|{€cK™)2ƒ9ì‰xºü•˜;Î‹Ò]Ñ„«ÐšÜõ*#ÿdiÙ:E¯J›á0¤=ý¹˜Ž“_¦±¨Kq–êôˆâãìVñYC‡ëÒöäîR¹e€â=~o &ÏÉf‚RÆ«¿ŸÅInóå²‹vùÙ°…s@ã¦ƒ¾òˆTµƒ›”Ö€¶M`×*zn®Yƒ—C¨ÉëûcÖlÇ®èDÐdè¦rr‡¾rs¿ø°»°Ái<øù(ýèFÈ4W­5™‚	FÆ¡FØuÖçÆû­DÔø çDÉñ5ùŠdƒ’ü•è}WLs0&g‘¶¶^¿i®ß=Þ…Ó=b˜‰‹û ¼á)üïÇ¸áã´JóðÙ ˆ†Ã½HuÍèðÒÍ¸j8TÖQ0wúDß¡¹SMò|d­¾a€:§Âh~<b7Ò5 ÷.åòøb=}ƒòV÷<U³7ùÞ¥zp¼°!>m0"åŠ6Û£*XËÛ¸–Í& F¶åQ SPƒ0îÂØ«8>üÈ2%_1$Žµøù¯qóæåÓ'¯ƒ ¨vt^4öÆÇØ„8qÆ<ìˆ=¬ˆ?ŠÄÇ7¬Ø¬~žš°šÃ×f‰ËêµrÑë]sì’^Ïf¦Ø
:Gµ¤¸¸l`ëš¬írjfZ9ìx£Y]À"BnJ§iLvpEeHKÎOÔù©p³Ìá‰øE3.ûZêlÂáÆôDl2×îÔ°‘û±WÌMFNÃ>=©4U¿T²JxZí-ev äËßýîx:¦B²Q’³¦ªn¦hBÝe|C¬¯óÎ›I:O‘ûý0í4§®3bt”Só¤Ûaþ°y©ÑtX$“!+ö‚¿ØËÉ‚ÐmÈŒbšõE<J»*-`¹ÎxG œ|óøù0‹.ïiÅTªÜíÌwæI'èÌÍ¡æùâj¢Kz¢×ö*h½Ah†ƒjòã)%Ï0¨Ã7äÅÕðšáÄ·ÏÄ¨œ‘½þ¦l;u9¯Ì²èÂuV˜Ê3XÓsô3†>æÇSt˜¬ÌoÝ©o‹að’fxNK¯åó’ªæÅ9Z:w¼^éxM$À·gû;<ùr.`ÝÀ¶éR3'ç›Us]š?³Òøó±Ä4FÇÙÃt®‰VO—kÙW|Í”7®þJAžÅÁc`¯›R¬öN—•Æê" ÿF«6LÙiHRæðþ„Gaò1eNSt§QÁM¦6K
Œ’£4.%5:†÷Š{TZŸ‹HGâôÜ³¦!°ÇBª““ÇrEtÇî³ÜÇV]ÃÛu±Ñ¬B(qÓ¶oƒ÷5Ù’.}à+mˆ´DÈþ×*cf}¬ì>£æØ°‰L‹Ë†§Lü‹ñê…e÷¹nÑÍKçÍ§ómÌ²¼YimŠÙòFFç+Ôe©õÖ'`O ¿O²LdKí¦y'˜AÉHŒ•«‚	Š±l£šÑz_¬å²ßßøé¥–àÀÁ@îÛ¹ÿæ¨»’WI’ …'7Òj»]ƒ £ðfWb)€l‹Ÿe‰§ÒYn+/€=Žª×+f\idL /1ÌCÉu »C.tÆ­+¹ÛèšƒYÖ™15½Ç¥kcXhÓÕÊó«yÔ«ÿÖ¸Û'~Àg|mä[œÑœ—*Û­ë½â‘jQC«³&šTÂ:˜#‹z;®„8Ñ¦ šLæÕßG¡ŽF³Äðx4þXšÑp—L¢4„>†ÊŠ„9°Œ'ü9KNp«QýŸ|ZÞ11YA5Ü#¥þãdª÷Lu&SûY9#R\ôXˆçî£p<Ërüj>ôw˜EÓ0";þÀÓÀòáÀÐcØ•øSÆE¡ùÒÑfâ/˜ŒxÀ«Íž¤0üýá4,òp2yçyxÂ*e>ÅþÄ¿Æ£	â7ú	èÆºý«-/|ñ>pw`ü…¹=Õ=ÓS€¥BÒú$Á·Q\„| øóà…øÅ®üðí—“ä„†¤§Åeº.4‡ÓÝë7tlãpxž'ùÁà4Å|‚ÑÅÎºö¥oÆÃ¸0|Aì4ý°=~
êéhþw—}¢,eŸàEú{!ÿ•Ãábyµ¯©¬‘®vŸ*¤½*’!Kä+ß'ÝQŸ°“ý<)žÂ2Ÿ0DOjîÄY–fJÕÏÒ$úAÀ	ÔXM^úSm‹ìœ¥ðôÉáDIâ€Ô'{ìÇa˜ÿÌ¾H¸ê“þ“×Ma*§7ÂI"öM@]öô—þ]@"´Ç~éŸ«ÀÙ'ìÖe
Ëf×>« ÁU1u\8òƒŽ±TàmrXNWé>fi1…ÕxnâUsõ¸ÛiµÝÐ¯º§È7Î!ÿùC‚Ÿ
…Ä¶‘ã¤=å½¡¿K™æ±ë$Lðu#â§Õo¿d–äWÙ°–Êæ’Ò@oÌÒ/Å<è›¼ÅüòêÕÑUG¨ŽÒ>Ò¦Ñ:Flµ}äbôø02 a¢DoB× &á´¯‰éá‚_ ®;M#Üò?nÒí¾·{pØù KÊ§4 "¹ÄbtÿJ%y¼
©´5Ž>ûäûÁ@‡aR–xð¢Lc8•¥ÓßìS‰`ûäì·ØŸ^‚æfê0{U0mŸèxT ¸:î…™ÉùØ(è¯pUÏðD,"½'?Xñ5Ô–Db‚Íëè¼¤Føä‹þ*¹Ô¤»„ÍNx¤InéÒwN“¼H³dÒµ¦h›þTMÿ'q¾‡¬\Rfxlpz&Š<é*•¨Âcé)TéŒ±Pï!ÀÇ\G¢È]¾
¼.8Ý(ß:—ï”¾É7×ËêÓŸ–¯E'¨Q(A@‡eù^‚¥Ò«áIX¾Ó“²8r^ô&_Õ ñ€¹ŒXO…Š 2ùZf¶m´W¶cØ¬ü¬þã:=¬ÞpÈ‰Ãk9ËÚ2!g¸æÏ‹œ-•š¢-×A:L	%˜Ïqì¯ß<ª¼¶aJ¹êõZ¥;†jÝÜm£RC­ÏéU.»·P |ˆ„¡,4›¾¬ÃD[N_ µOó0€ËŠ0}¯G¦Gù KŽàXšv²‡ARóbì.F´—|4ã­¶Žakw¨‚S:ÉÅe'"t)¿°LŠê%–ÍÄ/0V|Ítl»l¨Ý­ÃíÝ—ÁÁîÎöÆöáúÆúîÛç»;?®‹h·¬ôŽ"bXkˆÿÆá$?Mq;þ‹ lÝœ©\Ú³jPÕ•9xž J\3~1…_•."
„è]I, /ßî\ùárnÏGuèRâ¯âò¤pjÎd Ë³FŽÎ‰Œª$óa?ƒrv»á<9ª) °ÑÀI.^‡á„e\¦§22nyÍT-òŠùá×)¬ÌkN¡Õj<âê†ëâ”«j˜”û…V)W‘²ç†%,ÐoÝÎþ!|«Š ¨çýÎ<aÌØ12qŸÄô*JìÎ‰»2¹G´;2æ‚t3$QÌ[ÂeÊÏÇÎ¿ðÝØ¯Ë<gGCfÙ÷’ua“ç9M4Žs8-NvsVà¡©Ü³*,(^%¨ãT-†Jìz‘ˆ)ch+C•q$Tå©Î;EázÅsÆ*PªÕð7¹LOE
Õ—Éýzß¨{êÆ‹.hG£¸¼¥¼c+é áÌ‹2ÒçðC˜ ö¡á6¡–²Úy2Ùr•¨ ä«¶‡öýÊ|³¡cÖ¾:7e.Ö8lT`ÇâìN—°¡ÅÑ¤Ä>Ê^äÇßRmè 1.‰É×b¤9ÿd††ð¤Ák¿¾`ãánÏ%!æ=fŽ“3Žaç2xWvWž²EŸËKàâ'¤[›‡$¿PV¬¶±é\àÎ[…mj¹2bœ4;	S€7dEsk€æü _ž®.•ú:A¾‹AK{Ññ<sÃ¬¥¹é{’¿špô"Ž’× '«¨`h‰*1E,jv±u@´ú‡Ã;Ûx×±5Œ‘{RÓH Â“µÒÙ¾çOƒ×‹\?‹¢LÔÑ&cj€w&Œä³	ð"ÁîM¢ãN¹drövÉqx–RæF1.³_¦ÉYJö6Ÿ×—h_JN¢2ó*¡â86LèÐû|'9Âù¢»4¡ün‡~Xˆ€ •í‰ÌÁÃô(þ)Í~Ž³]vd>Ð·ƒl U½†ƒhü>ÃtOƒtÔß‡{Ãä(ÇéÞç½¯/dÍ°3s¨î’~bU€˜‚Ñûü]9…Yž?›Û•ÉÞÓ©W>t+xj•ye›°¼€•¦Ýc ¯U~9LØ¹MTG=*C†º:%Î›tñSéK?ÀŸÕ5l%OG{(C‚¤o¿«ñSø¦ö
;„ù»‰Bz9µIÉŒ‹27dÃì‡Ð™ö­[+„™Yoyù€
ßÏ†?9*-€oXç‚÷i2îvHG©Žù[XÞ/,,½«¿žÀY	P]rI á_ÇïÈ·ekß’Î¿"EáÈU_<ŽÍiŸiÏ¤$*(²0Sq	ûFLêË8Ž?È’å`õ*¿•º•/O±cÐ5D¿°ËŒïWÓ\Wÿ¡È¬³Ø‡1RÐb¶fŽU›	ler
T%1QÏg»‡o7v_>ßþö6PâqgÎ,ZªLI_™ •§ö!r
H¨°[Ÿ Ž(?Ôé`0¤0/1°Š‰0"²1`IiÐu ]Ãý«N[¢e¢Lïê”	ú‚¹ƒ“Å^¾«Ñ(zI2–øÎ€u¶µæ×G@]Þáé~/‹ÏàìÇ´òÝ ÇEðO,H8@5ÉË"ˆcÊ‘šÉ"f«REL³EûÔÔ9u–”Ñ”™•¼b‚5J9Ê- “oj×Àïc2!_«’’³Ëç”æjCúJRÜ€Þ'æJŠÓn'hôPÕÏEpã1ô¸ÈxçNNpé…->jCwµ•qÓ]Ø'(ŽÏ·GùwùÈúRFÈeúúñMQäùºx	Ïbd½QŠh9çÂI•:°,6µOTrAx¦ ÿ¬ç›@	_íïtMYÒ1g³º1rTí~nþ1:ámÒ¡êÍü¬Te´àŽ1"=†PRÍÏÞœëvX†N¥~QüÅúŸßþi{óðPÃƒÅE{¦?lmÿø‡Cs.¤í’-¼hÇéoS¦Óãò\ìå‡ªj7.«ì	Ïo²ÎRsÉ1˜Í¸x£ß¬)ƒícñ‘™ë™ª:V».ì%oþ‰2‹æ~²†y7ùt÷ˆ˜%ë¸Ôü]­.0…Ž@Ú8+<lÏÜ%ŽÅGd§X	 œw;ËQqz €i: 9ˆ²ðÛ .ó²þ£=œQ0—àÍ†eWŠTìZŽþ&ãÀ`‹Áã‡†J8æèòjj9¬.
Ò½Ïé&u/;(¿ãWµú´÷K* ¨–¢•Œ‰®RÓxƒ2Nî^¨¥.˜Ì¯ÍËRÀU9‰àUÈ£•3þOCð”tÉâU[–ž»M&RRÝ¾ÚáOÄ?b»E2N®˜†Ãä/È7Þ¯ˆ4=D±&ktVnQ§ç*·Xc	À¡eÑ^²ßkvAÆT8ÕÍ8Í†ìÇ0„ô'‡-^7N‘õm•ï{)46$ƒ)¹®²S\—Bô‹¿ê]£#‚_ì¦åf´{Œ]HÑS¢ð|÷øOqü3$¡wöq.Óh_øý²Ú>»Œ“í³WCûrzW7ÆÓÅö%Åƒ0-?'#C*Ëþ",ž'c-o5If\„Q5§šVÓ0Ã`o†QI1*Ã›ºçZx¡ž@ÇiDºïûÉš]ÛG^œûÇé:êk&iæ_pŸwŸªs!ôiÄlˆ÷ÆUE2³MW€ž`É&fDï'Û»WÃ[>&€0;s¯ß”åž'£v…ø<þçÃM”4E=2…®O<8e¾<ùR=•ˆÝˆrgu7â»¶ëJWõ9@$>Ã<ÿf‘¬tÃðá—m´j·¯ƒúð’OMÔJ7óÂ#'L·ÒyêÔ“ÝÝ	ÏE¥Ð´†=5ÅuJ®ŽˆÏ¿²·Ô­*]L?x›Ø¼n ·ô´Ú*TµÉš:Îõ_Ôºy’ÖužæZXµ¦—òÕ°ë˜³Íf	Cn_˜ Zà›ã¼ˆ©r¾…áA<J&Æª,_du–ï!Œñ]µ¨uU“d%Õax ã¤jéj’,]ý ³’æ?fa4)¹QæÅ”^ÎLý«§H•&8d¢2µ¨aÝõŠ_*	Z¥*ŽVyå(ÁuÇ¡®÷G1êØ»Ì}ùÄŒêË*^s“…K
«âõ(RÑì¶’àsó¹Åª_ý ÁäVEL m˜¶É\
É„áŽ$<çŠ’–[Œ7J”KIm?1«Í®’[ý®°Ö•W/§eP
7e½¸!ÛœÚéê4u\Ï£w¾¹|-“iÍÕX²jƒ‘¸À4
þQï¾£DùÕÔaGÁj­‹á˜ºÈ?R…½ŸŽbå×j¹:–stÖRG![Éaè{S•,ÖQ4ÕcÌ¨×Vã©¯$6«²šªú‚rb6È_l®¿ÝÜ^Ÿ'z•¨¡ž¶9Z)“Yƒ<7cY²™ µOXžCãÙŸ“¡Šâ6¶0Šp`Í21¨¹yM¦Am¤TÅrËÇ«¸Z3W^*jQ×€¦½9!æuFDÀ¯ù‹‹+bUZø^­ãk‡Äª¯r>¼^S²•[b5U¹ ^“)ÙÊ9ñY4qIbmß\\”
6IQM”3ç*p5Ë„~§‹x$›Q²bŸ‚Ñ`l•ÊÓÑÈÎå|)œ––K¦—Y%¦eä©N¬(s_/þñÇ·;Û?®oìnHÔXöbäøÇ	gÞZš$‹ø¸ìÂÊànEê£V<ŽzáÈràUëtŒ@õú€Ê¼×ØŽÚ@fÜÌìÂ°%+†Êeñ‡d¥n^ÙílF}Äuž@§b´÷Ìâ“
S­—Oñ6Y½þU71ƒ•ˆöÁ¥q Ì×5ñöEÛ´CíÅäµÙæ»‰Ù¦B dåDOË™žçôV˜Î(«'MÛ*1ÍÙ«ƒ­}˜­)¢ek¡¹vèòÕñ¬Lø«|ÊŒ©K¢l]â§)64¯2ÅmÀÙ:ÁPæ­U ZÎ‡€ìøã`8M2´x„-2~”vÆÔ§|ôOÑÒvÓoã?“Í’cTÍcà‚R•þ-¬.©ßFPÕ„ää¢ÐÎ_ý]ß‚Þì«@ø¤>O2jSÙ£J¦ ŒŠ”wa†¨žæ!ª’lníln©ßß}}QÂeïëtSþÎMªäÍ_1í&õ’K7ÿA#GÜë¡Py¬ÙEàMë¸³ýò_JzŽ5PRNø…˜i.è Œ›MÝn˜ë†ˆ3í£OŸ¤NÛWÕÕä“öÊë2ïv¬?rß°ºÛÂÀ³ÝÚ—ÕTð5ÅØåUš’îyïlZ7¨ŒlªGc8±Vo ø€=‡7Û!ôZ<¢œ–fˆæS¤z‡‰Ï÷˜¢X«»Lº³ÜgâÓæNS9}Ú©°®|~›m#ä®×F·³oEímwîóÝý­õƒC¹uEE¶Íû\ñå!žkl_9+ûWä¼¡,î=ÈklF9ÈA–¸v¢¢ód6ãº(ÛúÃ]:>õût‘¹v§®NÎûM‚¥ÿ†ãª.7¸ß|akogýåË­ýêaEÑÆ‘É>Pe8²ˆ±Ñ»¦é£À’EÃŸº–—¦Ï5W”÷¯Í‚2Ý¡»XÐ­ýíÝÍÝ·ë{ÔÔÑ´²\ÏéÚ+gWÇQº––µåDV*|ÌJTe±ªÖ/cJ¶(T•%ªé×>7¾0óŒzv¨è•—z³Š˜U:·›A¾p'WøLôÍ+dá#]gÑ&T7X´F%<®PÕ%>&·Xø=\I•V®‰:L¸ºý3øÙ}ýÏ»/&<HŽÏ©¢ï<Ó ËsoJ8Fã‰¾n«ø>OÇÒU°ÚÈ”*¿Úßá*ø»G¨-‹:ÇØ¼–5t(ì‡bõÂà4£ÆP±H‰ÒÂ*àóÐñ6Ÿdá[ºTo¿¾ð#a—Žâ¨u ƒûY`‚’Yfpr[¤¨n‘¥dýfÙê
™z¾“þy5ÊDÂ,ª}€!uØ·€©ŽÂÝûª>j/^+ìÊu»Pºù€ó):ü„$!YÁ4ô’÷ÉkfýM^ÀtÄî®«¿CûÒ
ß¸3‘2œÙ<¡bJ@OCö=£¥2â`Wþœë¼QytÙ3Í)JÙ»ç,™õtMMGi>wÇ}eN;”^Ò“çWžî“Må|Í±‹¹ÃÜeNÙaq¤JkTÄw×3Ê}Ñ¨s*“îÕ\
ç?eOù5bx·SÈ}UºESî¸WÜ5Q¥g2õ{§8n*{§]ŒÜmÿ„+«²s‚Ó`ié…ÜwûÖR:(Öèþ`éã«ì&6ƒwÂ‰ãÝvPu2Vöñ°LEoŒwÛEæ5­ì
¾srõß‹8¹wäŽz[Sº*l *wÐèéÎitè¦‘;Hý´œ˜ï|Ö|Ó•ÝÞ(?ñí^õ»óSXÆÝÇEY8¾ú7;Õª|#b‡xzüª Þõ¨/þ³Œ^§;à£+ææ˜{"<ªÅ@6`¢!é sTÂª¥ã<µˆjªÿÄ.Ë¦Žx€ÖË•§Ž‹wÆXêu_ìÔ<;ŒÓY8©º·ÿúBkB8!Eïvè:ƒu§’ÝQu, ¸7ùQÔÆ©OÊ)Jð¬PF‹jòó¯×zùN0ÝA:]	
Ajžzœ§9%P“ê%ýBŸ˜òF~ÿ{Vs&qò«Õ>è‹3ŠØQ½&zF}?Í‹äø|á(.>ÄñX‹zX4pºR÷±î½ºïh¯)¦zý½Ó•J‹Æ fõ¢Ú0w5³ps€5H™ië\;R™œgW4É¼C¢M€ê×§¹+`6‹Ÿ÷2=Kåôš‚#˜B˜Õ£Tà¨"È¨Âì!Ýu?ÍA‡ñrêÑ#ŠÓ8Œ!nŠ¬²Tr«ëœQ„[˜ Ð6ÊGØ)°ø:OÐ³Ûj¯8mWjýëµ/¶±÷¼}¡Ãæ4ÏÐKNQgèg˜¤í‹1ï­íË­³3š¹ ¤fõ =F€Z-Ð…µÚ 6ÀÄÂ9á?lQUð¹`^Y(Üm/ÛÈ©"ô,zy4‡™TÈö`l[Ú©“<íÒašåyKái@ƒ
ÅÒ"ÜKYšc½‡‹–2ÆðN–pòEdY<KoŒR#V\q„ ¯Öòaá19Åh9'•Ø3µ8#Õô¿VˆÙÇÜŽÖÏqÁà4ÌÖ‹î¢5¢¨3¦(ý\§ãMUýqõÂUÕÑGØ`tM¿X A²ŽÐ{•¾S'¥æÎ’ö“cÊÓ/B~²NLNÑ'äÍvÃ¾)Ytb+¼ð _€ÆxÀzä±ÃW5˜V«ŠÆ]Š+u-úÃûÑ¯8q³¡@|Óí1Ä*w$ç¤i\0@<#OB<ÔªqÄ+±ÛãŠl’¸kà‹Ñ%ŸNGáj}hÕÝJËª-òðé—Æ—îˆÌ˜ÃUocçA™¬Þ~ºþž@Ànl¾ºPB€5ì§ÃÏbO´ßìš7ïîïîlp	LÖ®3	ÖYTg¿ ºï±²^li[ZÒù*ºª¯—'ß˜NdVÉ¦:×àiÉÁJ¾=²C{˜@)ÅY8ŒÊÂ"ËÛ»g]9Ò•|7túÙ0L=‚£ƒú"9K­ôÓÅÝ$,xsâ¦à„²kpyñTä4nlfñ¯šÊU½ÞO7ÎBš›]×Ôô\º0€&q2ŸÏ©œ¢<ÀÑ¹m†'’ˆ‹¤Bå,f}F€þ‡öü.d¶ú/ñù>vAˆ’DIJvKÀ{%G[0¨ØYMg&ËÌÊØÊ•Ã±r–éÅn1í³ãÄ‘ß9½XÇò]Í­æ­LáØªO¾*1—ƒAp±-H	EØZ_0Íð¥”nhè^Û“e¢›„P"R‰G*+IÎ;¡œÁŸN76ãüˆ‘ŽŒRŽgâÅ^Qƒd ¬Ü½,«¯Æ4µ£m`¿©Â6Õ¹„7ŽŒªÆ˜lS´FI\°¦ O¹>â&„Bœ?#J:ÌÂüô†pÒ"“¸ÖÄC>ÖVo+èÝ‚;|ö…â¹O¿v£ù«ÜNò6A2:ÇI<¾_D¹(Á[å(K'(?ÌPpó\ÅF±áÄÀn­ŽR\ì Ú¯?'h8½vqARàµ’âœ/åƒÏt‹Á÷MG8Æ`Ä±VjI–Z21Ý7òÛ™Qøq^Éî1€sõ¢±R·A0«·¼kÞA²G£ôF˜­ÞDòt~q³9”Álºè¸ù Dbš‚esþÙ5[²mç[öü*ª»*JÇÓ£QR¹‡…ï·™mT¤ÚÚdªüÔ«=íÆ"ÈÕ!‚8ëàr,êËø\s¾¢?cj!#ÚD¯ßÝ¦uæJgÓ6bOÅ·ÕÂ4Ñ§4•€WKÓDŸÒƒÉqµ,$ù”Ds—¡Pø©V¢õêÉixï%kÝáé>u@•O²pT­C¤ûÔq”ÌcXµùÁ§)tÖëàÉ>50Y^ÓšË^šAMBK€.ãRyX°·¿ûb÷pwÿíþ«u³o~:¬²<*âÇðˆz'Åµ£æ™‘[íÔ¡Ðjvþ({aÜ½Æƒw…È£Œu„hDuv†jiD“²ÂuqgEat´°d•• F*»M€ËL-¼mØÒ©ã—9PÕCN6Ð‹&ÒzNŠúý‰IBÕÕqÝ$Öu=Œê3õ,³Ö‹x,äÉ²hŸz1©¢Ç­,"Có6dx>iÊ2óB;®]Ë+½±÷œtw'Ôxih‡\wÉ‘:·^.qKm•xß<uk‘°ù‡Œ¼òiÎ&²õa2”|
SgkÅÅÅ€ÿ¿`—Öÿv!r¶QLJë¶¯ÂÑ9‘’çöPª·àØßîÊU>Ô€a‘ÞÎr³óGë5¤ÅnËìaí×Å3·	:,Ö]\œ#‹‹‰ÙÐØgnQH¶×I÷¬{²°Ÿ%ƒøv ¯<gµ†>YôîG¶à<ûðáÒÒ÷â!Ýƒ”¹Ø_ýÇ(ÎÐ€Ù,`'5é¿D¯H‚F…‹%E÷~0cW%©è’aGht2‰‡)ÉÈ<
É$ÌB›‚ÅT‚q¡W‚1†HD‡ù3,@2¹×`ÏõŸHwFMtë"Ò#Ï7*m‘fÙN…!¶„¬ õ.ðR¼»™=@„„ØÜKë@U=í@‰l
áI“–ŒEU¾5èõT´ÕhEe½»/Çx&{½·iø¸ô{îÍö Êý·öTÆÕæ]Šu·‰î­°iÒ9³ÂŠ°&äúh.µ95/-!×¹	s=y Ø‹Gß\Þí Û¡$J³·lAâ¨3‡²@gM´Ît©½ ˜Qéž]–Èî:åµ34®Û6ån°m*Žè½UŒ·›Â$÷²ièQ}2Çè§'mÈû¦4#­F¸Ôk0NõáSýUã\ßãÙóŸë7‡žÊgªúYŒv-@BÒE Y ë,¬6²•D…€[b§äµDkÚ"o:îìPáÍG15ÿÞKtg‘cärôØÕÌG¡ÑZ#qr€.³usÂþ´zá@ðvc÷ÅÖþÆöúLmëÒÜ†~µÛâP€Zå‰.Þ¶;f£W"¤K3©¹KMîWŽ6ð.—ìmÿùÖ¥äâÒ¸õf%ïì`cïù<»<š/Å0é”Ïâú0‹«d‰E­÷þ‹•ðFžtÿ	±®ZA¶7çn>¤B@kø%ï„É47Å%&åÏ©ÒŽ¹­úØ|(œ/¬Ü´û%§æ=”iÉ3rãÙP0]Sãë•z|UåÄJÒÜ¥¦–h
L~ÿ{­Ž®Ù6BÙ‰—ê:Ýõ?¢¬L„X–¡ô‹…Ù Ía7$Ñßè?¡¼6lpä_Å „í¥ãi‘%ÿt‚éœ0kgKÍ·¦6—w¥¥Iwhjâ3›¶&>3hlâs{Z›øXíÍjoEmÑi‰äPF6èz~˜Í2^ÛKNNï)ÑmÐ»X³
6>}ôsÔàÅTÖ%^4ë›ò¯õ[ ÕUíº!h=ï6q!àŽÓ³Î8z¼ûÚˆØoü®a~ÞmÏ”“x"cp±)c‰š›pM£ñ‚}r€Z“Ù@]µ×hªæÐñÅÇ[Ï—º¶šÆp§–fPÔ¨ÌæÉe P×½W¾ð‡PÌ{dwx Ó8—mÊªº{ß]vÈ[ê“Í$ƒÓ«CØM5ù¦çÙXšË§TmŽé=ýUË§½}">J¤0ûóÕ¸b-ÙtZÇ§Z&Æã“â”¬’Ge›$ÆøÿÜQrÌ1QJ(MÇ[ÍQ<Nsòˆ y 5ÎƒFA%­Ž9—oÎÚ8÷Dh.Í›§|¨73ª/« æÓ¬©n=6›ía¬%LÑ~ 6ŽpƒS¯%è…“ð î°…É‡¦¿ë5ÝÍÃg§)zxÜÛ=8ôª—tþgyß³	êÛÀ–\Àp»Cü¦çÒ/Z6õIÅG¿o_i\@#ADjÏJ”-Ü¯ígßJÄMSß3¿åÆÊ»4¬SýrË·³ˆ|ð\?ù$“°É¢´|B¤E[ÌC?ìxÅœO>Ð™û¡	]T÷ó!prO‹Ä ùfªƒá1h! QÍyý°áõAŸ(ô{—Ç]µ·Ý’!Dhi ˆ>T…ÍŒƒ¸Òþt^‡…-$à¹89‹£¾'ø¨có)á1~6:Fù#L¥Ú†W§žjE‚|zÄÐPŽ±KË‹s¼º.avù ²ü)üœg|:^œféj³U‹ÉiÞíJLƒd5ÍÆé”Eè P)Ÿ]ýu˜D!éþáðÅtéë6;—Atæ²ç)ô1d
Zé Í²˜Þ£ä³'¢®H“œmvÄ¸ÿL\a…B†'$uÐ$”çèí5‹G¤HQ5ÇŠ.‡#(=…6Òr pÂ‰0”ûY:<ãÊ°¼Õ z¡H0›F›È>ÏÒlžL‹>@’NX§:[LKkK£öÕcT‡„Gaò1'¿ ‡wõ7göÿDÆtˆ$&"&†¤¡_Ù@ØÐGGÀKÁbqþÕ»äFî‡1±e ”pnü6{& ŒÎcçI“CAj¡b¼æ	ë½ÖðÂÎc§õÐ*-éÇ¾ ‘zõU‹M1¨ÕêA¨ýnâ¨]q½G¨ÄgõèS`+£ss™=¿ÔÃrÒÓÊ%AéÎpèCÁÍ’ã€©¹çw§OM^â0ð+Ÿ†ûÛ‰ºÞu7õ§.ÐXA¡&ŽºçqL”w=øòâ¢X¹Y
ÒXdè-‹‡áGàkÝý§=ÒTšÇ£¤”…bË$¡â1Ãesì26[G²8ü™ú¼x¢¯Â¥Wez™Re¨“`Ã¤8/ÒtøsRtæ|V•v¯²²£še\®B]W³sàæaWäÔXÕ÷YxõYg„þeŒTÈ‹C;á3§õÞ¢ü¸=ÑŽ’õ½í‹qÈ·+³•ŽOžü˜¦'Ã˜lóe$‡lW{ü{›:ù$yH£ØS.'BÁ5¼N‘ÅzL$aÍyÖ·1L§cˆ€G%Eõªla›£¤ä.‘ã û,7+ÒWÿµ4¹tÃP\LòQŸþFV~—Þç:Z.“Ïè]ÂrðÐ Vm–õãÿ­uN‹b’÷{=q@CaÞ0 ³íºHxwˆb¦œÊš*ûœçÁÏ4
ÏÏ’øÃSºÐƒbíï/Sx[øîÑR¼ÔäÚ©|˜%ÒZçíÑ0ÿì_0øZgœÂ0‚ÓXæc Õv›—ú£,]2&ãx¡ñ2S¬âj#¬PŸŒ@TÔ‹yÃ{yU_b'×5ƒpì¸4ùøÆw4¾`CxÈ‚Ò tŸâ“=!Ô!ÝÊrûbióNgØõÜáç½!¢˜†ÔÄ‰Š,¯4º<+Ÿ_Ç¾8Éâx¬o–ôëÚRW»Eé®Bî|+58ÍoÑéØÍ³ž¹!†[§ç¹Žže~‰—öTÊÑ8b‡ò’Í¥†W>L—;Ý¼'üU”¦!·™œà&ÕÔº£«¿“QªÝ Z,1Õ‡+ WoCšyÎ¾½ÅcòS[±}¾¶(Ä©ªH°…) â³{Y}¡¬Bb:-(>;,ËÅãtøèÖ*y=;âÓ¬ÊX>Ž†q´v‘ÔÄMÝF!²2ñ7QJô]–^Q€]±XMú!ŽšUãÊ3/=Iê„Ï9M€o˜ÚF÷£ø0òÇ´°ÆQiöEJk÷¢(í%Wû¾ÉµÀJ<L•R¸¤Ý—\®6¶Ø@Ñš]¦–j¯®,•ã%Š¬ð
ƒÁU„nôÜh¯žMOðpZ¿(Ñ™<(s=†VœŸâú™Œ>Šh,fûãˆ©O:mX‹æE¿©iŠ=d…2÷~ªHÅr…Æ°dIcØëcƒ˜tY‘“.·’’:åo¬ÁïMñøšà5?;iC Æ?¥ÿŽ2á!˜µþˆ·Îr¡ñvœéª™ÆâïYúq­³HÉòø¯©JÙ~FóæAs5×C÷«“°8m¾P íî ó0'h"ËÞÌ«•¥ÞejYìOITœ®] )nf¡¢µÎ‹¥eòýÙòh‘<8—F‚ïWÃËÒJðøá£°àp–ƒ‡‹ËÀ?zôY
¾[Y^XÙðƒ<,ß}ßVVV€xôýþ{%xðÊî¬+ÈÒ#šÐOÁÒ÷Ëd…UDVþrmž
€Öe?¦¤þ¢.@A/Tó'BqÊ%W¤–x³*÷giÎ$¢"^/‰	r'óy÷éÔíH>OÂfi°+7Ìœán_ˆe+âÚ¦öS_ý[˜Â\ÇèÒ;‡£b¸:Ù.yð5g{#…“Q9°
ÎÒÁÕ¿“IŠ“œ`œž0#) ¦éGÔDpV§«kSg1À¢)*ÝxYŽV¶l]S—«ö`-@!â«Káü‹N{‰34åªó(×8Ji\w¦×0ót9I¡ýh¯¨/÷™_©](.ÊÅU:)ˆ›3Î¡Î?}õ aíŒ~¢°œêÑÕßFF¸K &µýæ…(¤€
B³77“±€Ïq“5Y6× ¤í W÷Ð÷ÐãþÀžûPÍ£ÌC¡òÝ&ÀèûÐc!%*l4Ä ]ËWný´Q©Á-ñhÖãðSAdº0¨Hô’nXº‰}n‹Ãiqê£žaŸ‹Ñ/o£%¿eY\ºü°?T}&?Eym&¡\K“i&}ŸYvø^aå®vœß]_}WUäXÕ0ºßÕ.Qå’mU$Yýâ'_9“‹°¹• 1Á-¿V¸›©µÕ^ØZ¬²ü—sÝŠ%q¢Ä·ÿáD¾D8©×AïJËS#”ÞD„“m.¹Jào,Æ‰‡!à§tÂíò›Âˆ¸ª >(ª5Tc ¸*`.	¬!/DZWA)žEzÀ,˜±OÇb1ãb{=²‘Å }½o æ"ëÀòÁTP‰B(N&¥$gi‚—'cüœNv¶¶ÔÍCÏ@½Ôæ p;ùc¼ê€ö§èOIqJÕõ’{u11²·ëLk#_ÚYZ^yðð‘+4ªiaƒ`v{Ì|ª«Ï@€¯®øÆ(”†ç/i ;[7.­½àpxËµF@ó9«•°¸¡Ý÷	ÄíôXƒöYs¦qYh€Ÿ®3Âßö:*¡~ ÐõÔØfæGícUèïùÒiÎìex½N7üHÔmŽÔ¸2„Q·1†Qc]2^(¥øö|#`}˜žDiyŠ†ÌŽ™£ˆ/Z/ú(âì€-/ÂÑ¤ë0©d˜¦])KX%nd¦„Ü· ?®ƒ§‚8ÔàJâ§­u« ²¤Q¼f$SÏ“Œú²¶	l…ä£ØLvªÁÇèhžlìîìlmnï¾<^líÌsdæ˜ze˜¶LvÖÆCyG0° 5¹¿UŸ„Qg=8¸é••N˜ÙX[nX‡ ý”îgØ’?@¦„Á0Ç ”îEJv§EW#Ø–V[H<t“×åcèo8@ZrÒÅAæ?%ñ‡¹~ÇE‚)¢”yà/Ç.g–•¿8p}ÇO–—þlO×¡FéGƒän £0‡Î3« .®aá…pû-:_HÆÀ,Ì9%×OI‡:ágŒ÷û«¿¢‰'þ;Â[gÑ~)pB Ï¤ìº…Ä©AÎd+Cê—hk·mí·é†Ý™u™Îíø¼å j¿Ýµ»ÛHh_Â™Õžû.Ÿo8³ßîšÝQ/Ñ<¾Dó¸?ñ(¾Dó¨øÍƒVúëöäß£yÜ£h_Âo”cù~CûPÑ@%f‚ÿ ÁpzÚü»FogÏßDTÄFëQ÷æ÷Œø‰Â:}'ßHˆÃk9$×sèèð:ÛÆ½qÜÚTw ÿ"
ËŒ í6ˆöˆ»ÜÊŒøF‚(»X¯Ûr2K(e{ÔÜûG2Ò-RS¤Û^¿Ïc%âÝâú4… š9Ì>÷kiÛ1†6èS±ò6Ã•ßr ³
•.†/Âšf†G<¸O\„/:ºÚðêšŠ×À„eX»`/ÅëÚÿ¡(SÊ˜Ù@…îÜÔû"c¯¬Aö{öF7“°Ú¢ÅÚê±†8VùüÕ‡ñ–Ó 2Œ,¤a¡ª/Ó4~ yGÂi‘V°”Ñ?›3| ºzÔŒëë‹ðg/ØÜ ï²!@ù~|‚ƒTó“Msxº>Š *ßÏ˜â±±d•÷0© ç	NË†±ØN“qVE“Ù,›câ\¼Z8L·>NÒ˜s˜cœûˆñì6ÑÓ‘C;¦³¬“½DSñ-æÃ2ÁZŽNk¥àyy”Ü©—é(­ÏÄJ°Ûñ(™T»®'º»o¨ †àYC9C5r(ž•áp¨g!9þæ€ZzÞT¦ì²ZPöµ©8vòðêoƒq2Hy/cú†{‹î®j¡¯^%ËkÅe½*¡~õ|áÇ,Œ¦ÌðZÀyš³ÄAè3c-ôÞÕ(°oª«Ü~5^ÎYÝ1Åˆ7ñ°«ây6–·€DÞÒ‹³ì&E Uñ½ÛG”1–¬H¬2MŠ+<Õ«]á®Û!ö]ò	@eä	7ÓãaJ/:°6aÝÅ€ƒ{ªŸ|]]^{ðº©ša.ŒC5©|{d¸óœÁÈ*Zšyçp0ˆ'ÅZ'ø8Ì?ÎüÓÈdÛÃÖåNuÃ‚PuÔ5"…øž?^/¾q)Ù~…ÙæÂ&%t¾žgéˆí$,3O¸Ñn«†KYhÂêˆÑ`Ñ~-uŒêÂtåI	«Þuo×lL
õ½î 3Ðy3GýY$ã©ÅðE<œ÷HÜ¨ÉÂ5¢¬†ÒPÓÅžÊcôÉË)º§éÒò†äÍœ£ŠGc=ô
«œŠgnD¯×ÈÇxV^åSêSPa*ü§ÁU±‰ëi;®ú­<‘÷´p¤>‚cñŸcUÛÔvèÆëL•÷`9ûR¬ävüGk¬Kç¼Ú×X¥%ó¯ÊÕ6}•#j±õ­›ù¶Ö(ÀZ¿ƒ¡óld6›|¬6$ìaŠþa¡õ0
C&q¨ÙZ¼Ø:\»¹½>7/~ƒ; AÐ¾ýÖ­wRZ4iúèfX`FýÇUÓÚ—Äø[Òõeb‚œ	–1ÿª3_z›°vÃnP»'ét~@«Ä…fîÊÈj¤¢9±QZ³˜SØå^ò	ôa¢µâòŸÁÜÏŠŒ6h`lÚÆÝ¹ H·v…mO†IÑívæ€·³í³°n¿
Ã`Ígd¬¹ëtÝÕï¼Vâëèˆ$V®4gª?G›’b¸ÚlÎT§@Ž6uÜì\o¿œ¬o=‚Ïr|6:!P-ª®ùùÐïÈ»úƒCôJ%æH!¶CnåZÝä™:$PÜÀ1-ÆëQÄwö¥Iòm#»uU–È(êû¨®Ø.ùê‡õúÑºô8ìsíg’ÿÒ–6ÂaŒtÊ9»ºÎBJÐ±Þu1—½xÔúÆî¥ÕqOØxv·+;NJå|}©,ÙLe=•	*„€APV?Ï)@…ˆZÔ¬]}Tn+W|n+[9wÝm)¸ÙË‡éÒAõHbô‹ÒÁ¨C¢ÂÌD½ÇfG-Õ¦›=úÕœ+WçÜ³±q!š“ž­wè‡Õ’ÀiÀÜ¶Ãƒq­_ú„ßYXíÒwŽ SœÉW@_e,æÈ·VVÓTR§ÛmKsÒÛ¶˜*·kZ±§ž¡êS‹ƒÝÇú¶‚=X'¼ÂO Qÿùpóv!Jâø ¥± í·Æ<¶.>LUîm>	PÝ!ÔÈÃýíÂŽrgÒ|'“v«i9UÌXÉL e¼É»)°2&›ƒ}\Ô_LgÔŸãó>Ú¤H¹¦éL@¹4Èö"Â!Ófn(Aoq „på&<–Î{K‹Æ’!0K•0sÁ¶…lº1æ“«¹Ðe(cˆ!oŸ·ŠLØsî<JUæ/Í3ÈßçÐ£9ysÙX®Õ|
y³çDº²Wf0GÉI*f¿5Î «9u®LÆ9³h5YÁ8'‹*ƒ•rm‰¨›ÏTy%Þ0U®ÞÈ©re2N•½@«©RåÎùª‰¼=fl2Í&C¹9ù[3‚kêR‰âšrš‘œ»TmúÞp,Ü]Ã‰U“WRÂ¬'h¹ ~6º;y …%±©ÿ)‡Åž)°¢ÙÏç“‹w«Ä–…#6«">N
.¦‘®öNÌ`ÊT­ÜŽe“7Ù¤Žw[ÝõqJÖ‘MÒlŽ|cëÐµTÁ™¨gL™,»6wcØ»šÐç5[Æ0Dm ´é1m
þ”yÞ¸®^¼­Lün	Ø£ŽœYå ÞÈË»ŠÅŠ«¼ÃÈï¶ÍYn&Þ'4ž¸±MvÒª»Ÿé†jô™ïÁ—-£<÷zË”ªcÔE	?‹Mã ¢Ú~’ÜškWÍ x÷f»É~ÙtÊÓÖÌâ [É¦þà¶sÛ‰y†¼§—Qt¢•9öŽ¾Ú"˜ªå~Ê0i6ÙZ³Á5Ù9‡ÿ{]Ä6û?±E¸/ózéØÄ~æ;ìº‰›b¨¦¤b8­CV+}W¢g9­³ÚYfUc<¸í²n: ƒÉ` ª…ÁÖ`®þ‘¡l–¯S…Ö‡aÕÍˆÑ ª)Ž˜Œ}:@›Ž=àp‚ÊY}r! †ñø¤8­ÛtMªaPb¨Lº\"£éä/(¨Ôw>›ÎøXEE-»pb¼WX-Nã02¢±"«À™¼øµƒ‚™uPÎèú{E’….V„ª”°Ú+N}Kh!vèïˆÅ00úûáboÙ~Ññ,x¥ˆËáà§ç=ô(‡cst.6^Þ}êq™µ«Kº(ùÓt‹‚]ÝÚZßü4}ñ¹4Óå¹Ÿ¦_\¢é„¦ŠØôÖ;¦ŠÚûÅ.=o¹3'ëŒ=°U é™‰©³àÏÕâ(ÎÕ»’[8'üGiêäÇ¶N:C¾­±ãWM]Ÿìg  ÀÛ¬]|çÅ O×á­ÄñxK’Ú;bŽÅ¤2´ÂŽQ*O Ã Aúk‹z
‹c¤l¶Åtö~Ç¦‘û,äiVt»á<9¢²÷#ª•Pw–1zÞ³¸ËTÕ¬®h˜üy§.f	U¤ÅúºÓ&V¥©9îÁeî
÷(ÁoÃœY»<¯v§îU¢fvêÐÃ—ƒ˜¢qf´ËçæÖîX½ŠøONU‘Å¯ÈLÓƒ(´y~×íÍC¶Ü+·(è?cfM6M³g-Ýë‘çÓ1;„)9‰v‘Èð!â€]žäðµ{åV=/|ØŠ@M4Òü­gt±}ÂäYóì‘½4úÛ¥¡ZpuŸ`1w0Yî`µSå]*
Aîsi{«´=½Î,Íã¶jH†w—ŽõãU;ýÉ®ïü¦”‚P¹ãªfÅÕp~½•Eãñòq‰ÿ(9¯27ÆÃôc˜H*.`²˜qú!'Î Ùø\HÓ—†Œ|#‰CK¦ÃÅÅ>ý¯Ñ¡.šÔìPB‰ÍpËšÎ¤Xx¶ß±ºÕãC·Ry™£>96Ôã (+3«Ð	v§±<†-­Ód3åuÜ­êçèñè#z.(»½‚ÝîÍXYÅ:„B]£ ›Ôw2*dØBlïët4²lìb0ö	¶¬QŸ3’k{~b5ø-¥O…f¦4KHøà¬çš´› ×ë"·;Ag÷uŸÞ.Úº¯£¾×ØiVÄòàßØöÿ<Hõm €Ïcä÷\‡ÇøLØ‰ß4GÀ¥8÷uGÜ.¸çC¾‡H Á»£¡h³GIõ¹“mƒ`ðíwU{_wÀmlúÏaÜ÷pçûxI5”÷tÒª>w‚n*>#DP»R¹¯»âV$ŸËàï!JðöXl¨¤Ãcõ¹1Ám ÉMÜ„Èû©åEÅÃÓµQÇÕT¸ü5ìs¦Zð+ÙÔúŽåjó\}ÂÐJ<~Ó…uÞønóiôä¥ãîJ®È0úãåø°úÔ!R½"·M¥°·EIù07YòØ{W}#Öî|«©øNœMjŒÉ¹¢gÑëŠºM¾Ö“b¬o&>6§3NÐlPüHêÂ¦Ó¢×ÐNª€OÝå5$š›JÃyºÅ¸ôjf8.iƒµÍ¸¼³´]uži;U´Áj…í†2+_‰Ùgç¬¨d¶^Ø}ëO¯GYŠö#)¢HòQš§Ãs¯â’q”~rZÅaêM2ŠtâpzZ}ŽâÓð,¡Ž;Xï5‹Øã7	F÷¨ÕGã/–Ð\n9x¨lTìí.ªñ5ªÙrÔzZXZ|Xµ´ãjá.¥0ö4s„°ØUÍ,‰5ÐH-g{æ…Ç§hÁÂ j¡'dpø¤ãã$ù–"¤³	´ç}Hâƒá4ÉÈ$ÎFá™¹(çh[gQBê	~®xÑZ.Ïyñ‰±¡>Ìçzã"F·ëÞ	ú^o“
ùÎ	{L>ßÛÕÀ•1Ûò8ôË¬~èáÍ½EG:sSnß€ yõ÷(¼¬EgU7ø}ŽÏýAo¶qne0F \bŸ‰-ÕftPuÅ+âGG>‘*Ó’ŠÐ”{AEØâÝq8®(³¸ý6Sö8"%>äP=rÕí¼©ñ­Ñ¨WM¨„#­ä±G'ýåd'9	i\j	ã©{±½Ù0žŸ.h§Ã¼î^ÀdÍ\ó¾z¢ùÂ«™9Lt£laÅìšçÎÔ—/Ín´Í",áªàlMC“ÛVCtÑ?þH0¿Ýi#¾¨^Ö'Âh­“·›C¶Ó£Ìj£PãtÃlXÉB” ð$‡}òÚ ã4ÍÂ,Iíõ\'¤ÂÈîHÇdAÆæ+eò¿%¸NÐ…ÿ  ÿÿì}ËrG–è¾¿"…Ñø‚n|èa¶Ì€HJf[Ù$åî	^…T
dY 
®*HÔÐ\Íbþáî½èðDx5q7³¼ü±{N>ª2«òU (Q²2º-Èwž<¯<¹\GÒ…üÀ®%í‹«§‹ÚíŸvÁ3¯º!¶`bË¼ð`Q7‡9²$à¬æÊ’HoÊò$HW’ÇÊ¿Yæ·ñæJ3ƒú¦K(e¨ÇÓ%ý ¤Ä4µYŸëåWøààº).ˆáÇš€«cð?-|[1æ§Æ¢	lÍJã0<…Zƒ0J#Fo…ÉÕ?µþ:’Ì£V4v×:„ÍvWºúõ¸)s…­xçbªÀã·ö£À½•!F¦—z(B^Þû¶4Õ˜/Ú
º,²¥Ü°%ÿÇµÕÞfîÞNàÏÞYØ{}ŸÛd Z'ì—ÐeÎ8´£1H>ý0¥gcð¼“Ä²‚®UòI¸Eq_Æ¨(e,íl óL¥ÆÅ¶,c5gRU—òõ’„C@Z7kÑ8DJÌGóÑìÓãï“[ Ðõ]¡ö°8•RÎ´üjÕJHø€ßáª¨d ¤
B@sã0†8zXôF‚Ö	ëß$9XìøÏnm`D©7Š¨óï†Pþïã:it.f5Í—Ò«¸u\"[,¿j„	od‘Š*‹kjð±r¾¾Œ¬þËÅ±”qPÎFˆ/ÊRV}h–…öÅ»RUú¨éyO±)?ÇžÌËÓ(Í|¯9Èõ¶T•›‡Âm(i`´¹(”Å5ÃOÚ¶ýsôÉ|Š•è“¨¨h®ñÆ½Î¥ìzMþÔ#ÛU øšƒÛÝ½IÁízA?`Ád1Jº‚KÞWt»bÿ_”¢ÐÕ–HI~Q’!É"ZøGF²t1fý)ËúVY‰}Àn’ïÚQJÿeAËr9ÔnN²AÔÚíŸâhÜÄòövR»Å­T¦dþRé6Ð)YE™&4»]¸åSMƒmÝ»˜—±v}ÓÎçÀ\K'2;D²R†K&eôh‚ã«­ÌéÔ±Ì¯ƒEÉÅ?0çÕÜhì'…e¤ÆæÑ­òL÷^Lñ]}}öàvNÛEs“n-{ÐÜ¢Vsê½¢æð¹Iö=ŽÝuÚô¸·×†}Í:Ú(¸7ÇgOj“·lVÑ9ßÙ›&	Ð’çi˜<úä!™é¬-}»ÑžFýo*í¦ðÓ~"¥ÒOi{ ˜ ÙœÒ‘¦ØŒNGAQÊúbªé°þ<Ó£ˆýQ4Ÿ…îº™„?k¨¾DÜ’æ“òÃ4ü¦RWªÚœ²Mëâˆd˜Y<ò.²dêÝÃÓ«ßA[y¼õc£úbŒß	kj§1Ü^@@Óòîƒ!•Õwƒ,¹ú½7òË/•öMcÒ|dP0½Ã4þòâàË ^Bà—•Í)Õ7lÖ8Ø8!›@Éš»ôUQY¡ÊRuý¦Îj÷NšùŸK*ÂYÄIÑÖ­yFŽ-6Áö¥îfMÂqx³M@ÏÜªòEÓ>
5Y Þ¤fA6MÙŒ÷¡#ÜRåùw‰Ë»UìL&	`ÿþüw±£òÃ´yà$ü	æ">{ÓÔ<°ô¥`¨V*ê?lPLÖb(¹Å1zÃÏ¼³ê|¨Š<„™¥¥¤:ù06¤tämäesiRÊSó»¼^l¬ªMï ö<ÀÑÈ[P>}º/Y’­ŸMŠ¯MúöÄMïjM-¼æÄsöÇ>‰{3=r™ZðÛVVÇŠ™›ß õSÄT·lŽÃ@¼Ê¹•2öXl
ù þN“0çðÇ>ùÂZClFIo®Ì`(pïC…˜üáàˆW…ø·'þÁßÇ~‚`ðSXŠÅ‚ŸöËò·ïëù’Vÿ	“šMwœý;‰ßÞ5½J2¬§Ü
s²qjžBóÓõz
eåsçìÁ¥­Ç”Q#ðÇÕoš”|â¤ªÏ¢ü×ã(2Œ²ÖjûžqR…Ü|4b`2	’€TåA˜e<ÅW\kGaJ»ú…0‘–Éz±nñ·úß\ 1¬ybpÍ/È½>¦Ü6¡ùŽ€Õ0°´9®Ë„s:Á¬ÉV¥ã?OM6¼¦w¡ãÆQøß
G–A$±à&Í¥B‡^EÄž¢öw(‡j¾E¬‰veµ_f‡T‚aÛƒû<`]¼2XÂ–ôu·m*úT—ÊO«ênƒ4ä,¯’!ŒD?•øFÖî:¤Qºbß”•ˆIÆ/_™¶Í¬G4Ÿ’]9‹Q^åû‹a £Þ••f†çg«ÇÈ
zF¸X/QtÓq ¿œm¾5ìgF˜öJšW0ŽF8Z:‰Æ%¿Y'oJx\ftÆ™:;V6ƒ$	Oƒq?&©B/Úmýwmv ß·+š
[‚*¹G¥ô·¯”=íò"ÿA½»©òH0šÈGxDÀÔÆ'$êŸ· &€!ƒ“hõè	þÇˆí[·{–òÙ—ñoµ Ñ•ÉHün4*¡¬*m4Ž5²döçß’µÍ90wp»÷ÂÌ`€æ©µ0 ð§«WoGÑdŽÖû!p7@…gïá/›E½ ‹ÞXL–\Ý0R:{{‡ñonq72‰‘ç2g²Û¡_”Ñ‘e¼\˜ŽÕZEÃEp~L§\W‹¢»•»±½oÛ^þû–°Õ{˜B0õs”v¹²‚<$¼±^m½pÙÓÐ[ÎŒúõ¶Ïôy†ÎrŽ×’…ËÊ
ù>Nº°pKA†áóBò6‚»°µµ²»»òoP<¦ÄZ?J0u¦ìwàìÐîÛËö„¾ûIiû»¿‰€ŠOŒýv:FY³Ñj8mø´©L˜ï8Ú!§ûêömw¼þârEü½&ý½úâò•³Ÿé;,'Çæ‘@‹+‰ *–råÄbµ–»W3Ÿ "©NxÙÙÔÀ$kUyú îß¶3ø¿d¦¢2¹B£l‰Ó¤¿"ùºtå’§ô^‰ÆÂíÞYt³æªæñÕ\Ï5ÆýÚ}qÇQÉ«z×4qüºàT7é½Mæò[®]mé±ÙPÜlr¿Uásõu¬ÊûÈ=+2žkF^Š±Èz•hLý•˜ú›RÁ«’š¥:*ÖÿV}‹\ÄÙeÀwsû&§¹C'‰Âô1“i2J#ÿü•Í7²\:…f'ï‡~òîÅ¬~‘‹¬]È{ãÓ­/ Ï	tf÷P—5wÞ³3¨9‡=ƒc¹Y1ÁöÒPÈ;ctÚrÔf›â‹œáÃýÒ6`	²«ß®wn×µ³£ÑB·u^˜ç­·TJL¦ã²ä1­•¨Í½ÂÄgòKø“,˜{mpÏÛúö—7ÓŒRËƒ¹ñT¤ÊâÃÙÚ5Ò•B˜­IG˜±DŽþÙÇšT¤}½‰áñ•<?ÔZ0fq”÷Ã>~"&i¾ø‚›—p]úèæÇ¦]Húìçï³õ!´t*’¥U­nTÄb‰KÞyÀ•-ûqBÃiÃiÇªDã+¢­á½™´åðzÕ˜œqÆ¾2”ïÎx›÷% 2ùHVÆó–È}òWð>½A³¢¾¶Ö@(Â£õC®O­™˜ƒG½àÂzÓYWñ÷ŒÅW6$%@áÔj­0²S\Jrj!¿
kýKòf Žê¶/ð?\2öoK¯-;¥¤¦^À;Ú9¯ÿ‰ƒºÖXÛUÞ/¨Û½Âw*¬D¹¹`þ÷y@œÎµ‚¸·RÉìJ^ér6Ý›7ù¡—$êëÂi&³xï¬c‰NM²½G\§að‰Ë¬zÆ‰Ÿô†Õ!·9msiú—KM³3ÝI<ÚŠÏ`Ö®1˜5—Ïïb´g­uÃ5†·®g[)‚=¢['…ˆÞ’~Cþ™~_'Ø3ïùz#=³AÜažy=“XEÙth‰ÎLÈ(DeÐ˜†Ä!Ñ8íQïéQÁ—âÏn/èÃßäÒÖ	Lcž.‚qÜE¸ .Û³wƒyfo?O°j{hêJ@ëŠZùÊ‰šÁT0ÔkÁJL>[ÄTg¤>c@¾o&Ì=Ÿ&áî¥QÚ0ø!Pòvtõ;ÞÒg(|i"{Æ8Æ(–~JœäíóÙìîu¯þóê?öÈ£çdÿ`ûpûÙæN÷)Y¿×^Ó1WE@vnmvçu0ëýOÅ+<Àû¸œãŸ8ÕŽ[³ÈH}üÛ7L_
ôÆ­špË:<û:|6Ç£ZLK!jÑ\5æjÔ U€láq‚§EW¤›¢1~4­5(Í>[ä,œs5U*Í´8"5Ñ¼ó”¨‚u®ÝqL¬ßÓ|‘üX'z`ªPš …h>?ÝžÓãq¨8ûgp@¬­_ÄÃÞ²ìWSáÒ¨@’K¿³e"º¡ÓpäZL|v×;ÄWŒ.˜´~ù2èÎëÝÏîúøÂù$V0ÍÂf7b[[y9)1…y.ìÁšEîÛyv¸I¾4ÊC–˜½‚Æ
K:žâë„Yì·°ÅÂ	˜E ³ËÌ9y2EÇElôŸâ]ü“wbíƒúÝc[nÇ¥6²žÆ
VÿèÌšvŽ<$Ïè4U’l½DVòo­y,mï‹ŽÓ€:nzŸÜ"ÎŽŸ«	´-‰z©3v8#Þ¸òÑÅú£å,,!§Ì¬Òº«dÍÎaöV1«²><*Ûí‘Ç;Ï>c3ZÞ6còóg|öià3¡ùŒÑÈMÁhÝÍîÖg”FËûCi¨üŒÓ>œÆÔºŸ‘Z­KÅ»S^oq	(tþõÔÒSV”ãuŠv_©™®´i'„™·;O	Aµº Z¤
…Ÿb’‡kx[ÃLá¿"êº;cƒGÊ\„]Å²nP±\°çQ¦ïêÁÜfPva3ƒY)ôµì=]UxÍ’cÃO%ff_”p/æcdkä¯†H*åÞæ÷l±Š˜­ùÓ¸ÑÜü:SÒs¡ç†Gy{hý~ÌgŒg·GòŽA^y«¥h¦!Þ]¼±HÇf£[Ò.m‘v5¢¶yï <ÏÒFÒ7¶†ìA–¶À?ÍUmôwAa¾d\¹êë’ãÐ½U{LoÛ'#óŽà#bô­=0Ú6Ù‘<¡9Hß{ÄÓYòÎÊoƒ(ñ]®·âžíïC…þÉ2ÙÜ{út{óhgïÙaûÑÞîË­î2áx×ÁÜ¹Ô¸7fpUnÑîØ§9X@+CâÀeQøŠ2·/¤ù 	
WÒ©ù	ýÍ/1·M	Ú¯fœÖ%ldÖ;#Í0Iì	0ÅôÛIc¬€fÈJÈ›(DŒ”6F™‚®âÄæ–nºEµ®W9\’!c·§u! É¡MD-ÇnŒLBÆ9 @OfžL‚ÇÂ¿5-´Ö=/Ã·ÛïÂ½Á@¹÷0:~­|g"—ï`ˆŽxA”DÉ¨ÙØ
Óð'¿C£ß“0—·ÑX²ƒŸ³ÜÒ§yœ¸e!ØÅy!¿1ôN'á(~w¸mØ _Èj"\ii+÷Rì-]ƒ×}´i,æ¹«EÞåšŠ¼IÂ—%Az6'-¬+ûªßaB‰|¥·ñS8ePZh'$y½Ù’^¡ü@Ë˜òäVxìRb«j˜*Ãì²õš'›Cö`*Ÿ¬	jUª\œ	êc¾y’êã|?ÞPóÓü›:&¨yÏ×k„*†q›¡æ5MÈŽ%P2›¡ÞÞ4‰4¡ËKí,Þ9Üã’ä’ˆ™sÔX:^5æâÞÍóvÃe¢;ÚB9ÃP	%šèßp-u¨<öÎ šÆ™¹âÏô´ÔJcˆ* ª¼	µs”ö:V%@¿“#u]ˆ™óMƒ¨ƒh¿Àš^ Éia0*Æ3&è«a0Z` þ!¾Xæwñ&£ó*Ø«¶·ÁDDž\_]¿ÛÖDú4™Ž–¾ô4Šžp ½dg|õ{O“‘¼>Ð05?
÷ºíªRB_`l	Ü<ŒO
òŸ7Ò¨ZñÂûëÃ^9?qÓØÍa-NšÀ2U·fV 1/Ô“‚»èHf/õÆŸÑ’ÔüÆ\.Üx“$•Ïà6’+„¹tª¬y3 ¯,ÿ~Šà7¯ÙŒ"rZ¬gîè3Ž¸ŒgÜ&2›I$i§*kþlã¡ö»—’n½YŒqŒ+¥€G2s:sú ÿÄî„Æ4åØõwy'Ô†˜×›Û¹ƒ÷›ÛFš‚…]š¥‡œ™¥ñ¿˜À,s‚ÔžmØ™›>	&³7Þz ³´ìRíŒ©¥>nˆ1•A$Z ¾8
(^H^hWÒNã$k6ƒerB5îUµµ‡h$nÆ£I„Íú¥6¯·È0°¾ÕŠ|»Iáø¡¡!I"ß‘UcEŒfƒL,YQ/‘/	ì
*ÖGça¿¹f‹gÔ!Uc|übîNÎÉœÄŒ(:Xø"Nƒ	[‘nU6ËgÝô£ =Ss “ô·8A„º¼ƒ_FA4Æ‡ŒAÈÕ±·ô¶Yw¶˜íw+ÓµnrÃ“Òîh7ÈÎÚÁIÚä›·E¿çÍµeu3ìA³äƒ4n±3=KŠæÈ;`Ë8P'Ý€Ùo„hb Þ•‚;×ICÈ
,ÊôéˆÜdœ’§i>‘BUë õ%Ï³r«áŠ½×N-›ÎŠ?ÅÑ¸ÙXi,]^4ˆ#ÐoË]å"¿ÒÏÂ¯`J0œ‡oqBŽ]Ë·èy…£0	†}¿©YõAóÎÌ1¼OìçRNÆu;PÍ"…qæR<ç9–n „Æ‚ ‹ÉË;eqŒ¿»¢Û—J3‡Ó9]þ«}OœAí&>)¯èÄË„÷&Ý-Á YwÕcRÖQJ0X™ñíÁb}Çò6´ÐUØ­¹áÉ±l>Þû8	oJÍø¹Ë•¾Õ™îºP‰·û…Íï•÷åÖÛ%£(¦3Ñoè£úT3p`”_Xù5Zfxü[Ó'Éœ_ðk'?:ÉÄÒ¯µô„ ‘3ÿ‘e%pÕùôbs)JÅUÄk~ÜÄ«nÕådQ³·¸™Šr­ž*Eq]Ý²÷Ê}È¼¾Auk£?sö¢¸mÑE©åïRmúã½ƒíÍîáÑ2¸-Ó‹â›/Cò…x9ÂÅêS¯Ûçé&S”W¹)ëí‹ÁÂ<fjÎÚß‹¦(5×ér»ñí†9,rí×…•ëàS—«OQ<ym–Ö+È«eÏ¡¢¸6Õåûâ†%Ç#”í²\v_òìÙµ7†^ #”$”¼¥|ï´Î©J<+løÞuZ¾¨ÍŸ>ÖöÚ*Êi¤'e’|­r¢ãéÕU”Úþ]ÕÑ½·¨â&€ÂŸ^Ô¤Þ{é“”bÑ”eñîhEñàwUµÅ1¼ÎìvIÞ–+Áp˜ºü†ÌÚœô/›ƒñ8L>
÷²z"zç2êòµÏ]ÚÓŠuˆŸïìú]dÞ§#L7ãùà5pz-ž0|Û×3§ýïÓa>ÇkÓ"Èúì¹0L=B“¤ Î$!€ÂO‚!`‚ªâôšáê&±H*ýöRp¸±D
i‡á(×‚Üž
ªGÝÞíþ†¯¯ë¬ónÞaë­¤´‹l†§0PÐ„Q¢Ï1 •ŽÂäêŸŽ:Iæ¬]uaU®*W¿ž˜2½ñ¸û¦ dX¾'”a¡V$ýK<ýKwa°3ùv…õ¤kWmÀ4à?ˆ5s‘á)Ðs[Ÿmš=ùæ‘MTiœN“ª§Íg³æòà†gU =3Y¼
p–ÆÈû|f¶\Pô³²µÛÉýD³Js<[/ÒD+z'ZÏƒDñzN2Å'è"U¬š…\ñ*[ñ@Ú\å…Iä4¤ÄmnG »ç{ƒfP°EK¤¥þv"ýVW‘¡Jˆ'Bl7ó¤äyb5ò\Œ‰§E«³P£XŒ•+åcÚõLÖ.'˜‡SÀ^Ô\\–¦0›P6Ï4¬ãú¼VÌôRá®uœáÚX™A¹¯Sëï?í>{¶}°L&~Z}t®ÉßÕÔÑâÛ5Î…ô{PF;tÅõ”Ðn´ÀÍše½ˆñaÈ€íþP
dîéWSŠYSÚâYõÉlCgÖ'¯ÏrI¶ùú4Íb+ß›Bmï"".ñ®
ûüÅ[š?ÈÒ¼AÚbÐÑìšÉßíŒÓ^qÑI—[Ð‘Y]C¢[sø÷©ÆbŠ%E5A=GjšêµŠ¨-;ˆ^`´ ÷ºeXJ7ÍBkÕ;h©Xš¢ß›ƒ´cæi´7ùŽz“9±Þäsƒð¢O¤lÚÿá ×äOu£ wn4ØÊóûÀ¬žâ|dh7È0RÛgÄü $h—&Ú»‰Yžßà"h¸ýXˆÏÍØ|r hýÈÉæáûLwøŠîà!ÜÄ{¬Lðp—?4ä~D”ç¦‚l1»? ¼Ö =‹´ZÿB<%¨AûûÙ8ÈÏ8ˆïÞÂS‚þÍƒfz()Is+
Ò™¢rÁœ= ¢œ£‹›euÄ_S·5‰Ù–ÄiI²;ãûímH`¶ð`ÖgäúVš\´ž&ú´“ò»ÀÒ¥;—±/Yjqb5fÚ5¬0'EžëRÕ°€X~+»‰Feì¶êR­*ñÏ0Ž¹úŸ,ŒÊ¢(–ûH Œé)æ….ÑË-u‘ËD™ëçó—„Û  ëææB Î¯ 6Ûœ†x3˜áy„
ð±Ñ›pÎzÃ²ÑmÄWÛ„OkÀ·}°³·µ÷r³»ÔÝìîyZò9ñr+¾Ü ÉÛ’ÏgV+¾k·á³äÕ±ßsYï™ïƒÉrïÙí½=²4˜L<÷îûî}JöÎ8Ož’îQÖÁ“½ÿuè”±-îžd£UPøù Ç,`¨ðîÅ#øÁ\†ÑéÕ{Q@‚$‹@*ùÀ*ÜCÞŸ”ÎWW‡Äÿ ,ÄmõÏZáÑ¦oµ<kØ4¬ÏžR_õÉ„ÑðmðŽ4»û;ø•q[4¯ÚåšßD¼µ¸žRlñÎ²l’vVà2O[p'[ã¸•°µñŠºè‡ƒ`:Ì~d:Ý“8cÀÓž&C³.÷Ñpšä5tPT Z˜Åõy2$Kú×6°K£¦…H8(1ïö‹/,un±JíÎÒ¿EÙY“nìTci¶¦)mklh§çùV¼]Ý¾`ß]¾²QË’%èCÞ‘¹‰™~â®Ši W}‰û™ûubÌJfNNEŸýýèåæÞ³Ç;O–Iƒä7Š‹w‚5uø^¹XFÝ:Ò†°oÈ/¿A0LaAYŒÁ~7ë`¤ JGÑÃÞ&MÇ*áû.È(„ÃïÀæ£°UŠ·QÎ«q´‡Ô(È¦,
hpËÆ¯ÕŒ™ä'é•ˆ”2M>ÌªCn_ÀmØ·48/=#ÙÖdøÅÈ{šÍªïø˜UâÞ4í ˆ\©ô!ýO³a4wC›¶áMÈ%Õ”…OÜ*aŸ3oì d:
(} –£äeq`V(ua 3fsá&á;š€@¢É}× ;‰š•`­À}Í¦©}†~Ð}8 Ä ªã©Þ"‡´kqœB{€„¸¥±÷CÃ	èé´×ƒ;13¨ç×wa—÷1FaAï•$„ÿ47÷Wö\êR‡ìåüÔ$†Ÿ&P“êžIŒx žÿ®~%?OÃ|jDÜ|T Þ0ó8øù‹¦;¨Ÿë«š7B¥ &7ã·I0ñI Å$g±Øäâ€Aâ4ËªfóˆªŒÂMJ£ÌÈ„s|Á°:t"mJ‹Ûð\­&IÜ§0ÔÏ;Úo5
§Ðª=´%^x©­] FgÅW­•PÙ'CÃ-†î3·LI»¸afó, nv‹K0{“p| 4hQsoûÙÁÞó£íƒ—ðëË¶ÿ­®pc–U˜¤2•¼…¥ëS‘UÒ×­8i½YkµÛm}u“\çKŒýCøŽâOƒÂ²– ÂH0ŠØiMA…3Ô´%0ÔM×t—\\¶ŽùrØà¯íÜuyu¾vD=+—le{½9dð {~ÅÍ+iªl‚„+¾e¡HÆ¹Ôb¶=¦]f´{ÆUÔâ¿$×¼@í÷b{S¸n½Öèß6@??“«ß€Žã7pÍá L¸¦n }Œá»ŠçÎD¿ÓÕvØLB÷ê¿“(NIH¢q:Åé€h¼¹ú-UÏüS%‡»Àxù6Ì×[—ðãÆå¶’Æ ¢£ÚÉ’°…¬G˜XÇeÒô‘“¾_|9íh(@—“„Ø¢[¹nd?’fô½s|"^štxÞ ZáqÿØ•o4¾;D´a§Ó‘Øäæ~ÐO@¾ê'ád]²Þ^%agK¶p ƒ¾»·µýô™¬ìäX„#4Q‰~°˜‚¨öÁl
f›«î’ÃÒßB$A6>ÈÏp¥Äv ipšbÒSJ"ƒ.ÐÕ¯Ã(SñØ…ŠÒO•ÆIŠ\øçNà4	F¤É•/‹–ñÌ¯QÆ·¨ªüMÕláøM$­àM”ÆõDÀŒ/ÖŒO gx©*½¨4í“ýTÄ?um~¯,7Ÿ€n”×3Éu“r>71©ÏÔükŠ²ýÉ0éN%÷'1Ðä´»Q–$5<š1Š\Úî„b³@Ý:M¤úÉj9ÃñY®¹¨¾ólD¢¨ÞÎï,x™†ô¿ÓI˜Àß=@ùÁËµõ;³»BÛ©›ì§Fì>)M'WgîÒ yÊ?¾Høº xé“p þíåÁÄÌµG]ýúp=½`t¡ÔÅžñ(}Óö˜CÚ8¯Å7‚héÌø~š¦Y4x×:afôjºdm”GÞ™j?ª%x,OðÅó”—8h¿ú¿ ØþínÑd±¹4#jm…o¢^¨·HÓÙ•Z–i³Vt›Û×6¶×™˜¸Ì?<ôëåðk…#Ò“,üwT/à*µæOà|4?ÚÛê¢j!ÐK¢IèÐgvƒ4©Ÿ›ø“à4@½ªí©f?4šDpSB’Æ°CQF+P=n¡“È¨#.üo|õ?€åãtÉ‘óÍæYàò+ðÉh°‘¡;ÓXöˆ><
³³¸ß!ý½Ã#g;w~eïü{.fñÈîÕ¯§QÚ©à¬·F@Ù¢7prmr÷Qe$í ¦¤Ï
¹y
Ó4	ûômp‡@ö²ÙÁâ\5ÌöŸ™…ióÂµO3$8ôÞØœ@óëQÓb‹g:Ãy¼GŒ¿YüJT“žèu)˜ˆT«í ‰l€]¨ê‘?àH(GþÍ}ŠT6s¤bÂN×_dÎÐ8Lãð,~»3þ)ìe»po†Mä@-þm©97T*¢þŽâ
òE‡û¿î=»öMô¥ˆ\2›Ž@,›à	;®dc+:Å­ŒÍ@fŠ¹%ÆäÞ½µµ¯EéÌjÇE¾éÈ…EØÜ]>›ŽN€-zˆëh'!Ž›+ÿ{kåtEBû½<ëÄ‡(ó(yÖ1\ÅâOXò4:\ÔgB²r}OÐm)‹Å& N{¨àØ BÐ›­¢nKÎ÷‹ä9“Æ:ªU!˜tO§A‚òÍðt:Fž3Ì ÃFþz Ù'¼s’++äqœôh¶CJïIï,ì½&Á ;0(ì{ßì{Ë
 kÔ5€ÌØ¬—(Û7mô¢,©EÁL{ûâÚkN>õÉ‡]aŽŠÖîq>	„+ñå2¹³ººú!Y¯Â¢œÙY£ù´dSÝn·?Qfì4™{^îu2/ûðg–¾á£¶3±fcjƒRíNïj¿ß¥¨qàŽ¤Äö0ŸfgT!»J6L1n4þ¤£rX$@{€üŒ*€gáø˜Ál ôÚËðý@‘@HéûÐ8Â¤ƒ†a¨÷˜P*:÷¢Q Sc
,‘Ži±ö`•†Œ¦e‹ýÇY…Ú#@{#Ô4sR¶L¢ñ ~áÉ	Â	ÔÍ>¤Òö ÷íÈ¢9µÙceÚ.¨«Õl!µYÒ0vN„Ã»²v43§ÊÙg8qeÓØëÔ6¤ŠÔ8ÆZ[öÄ•@ýt£]òöúñî.‹âÌ¾†ÁØ±¥Ôú'ÙEÆdÄjÐEKêjŒH[õÚÖ¤û‹ò´šGE¡ZÒ¶ZãœXú“öh¯éÁô6ÉÔzu
˜Ãûdè$L¤Á9ÛÊZTù•Î0ˆ£ÇÍÆ“ î,"æI»ä;¯ZÂt¢ð®Ìr§é¹ëÞ4‘CÍÚ}¨æ&*tÉtü^ÈóF¯ÝÃ-ó^»2Of‘GšÝiûq¾õ¶ÄL*5ýÚT‹;TAµ‚4:p2{ëÈì­åìßÛÖåÅlMû|Æ¾Ó<¢Ñà,ýg®¼õcÈGÿ¦ê3A¦|P+5£/TKþô{ïmN®+¾²bQ˜ ÈžÅ=sÊ¥_¿	4:qË@åb°"¨Ý³:¨ÛÎ#»¢Zê–ãW‚iiß–Ô«~˜X-–êÎÚ©ÑQ‹—!ï[’Â=D{©¡oUkÎÆ¢XÔãEñ$ú¾Õœœs,>·<ô*ý!‰ñZl1èÅ«On²î«ÔÛ(m´¹¶‹–bó Ü…ðŸ{Wçb|Zµí$ˆó‹Æq‚¾6Ekþ™7=ùÏüÉ¦qùÊçà<yy’í,~ŽÜÓ&pOÍ%<®±µ}xèûíÍ­=kˆ>Qü™Ÿ|¶¢Ì”×VÐzE©÷Š/—W†}ö4ªUþöÃu÷2ÜðÐ™‰âË¦ùäé¥.Uû‰^.uõôr™Ag/·þ^.Þ:S¹¼O~òy‹·þvs¯IfÖÆË¥>·¥jéköhõåbRÓsõY½îj)î•†ËdÍ­Ä×å©Î—Ël`*,,8ºâÈªV4”rñÔòË¥ÎyÖô«çÉƒU‚€é.b€ÊÔ\9½—r+)QAý$¹,Ê†0jW9¤%ÜˆÑ§OÅL½\áy3gÎð¢¦Oi~–‹†Ëy1%>¨q˜ã*«&’­%Ê(ƒƒ¦GÏY]îRá…gÒ¾m­­“3ü™Á¼/éQ)çkVròÁ8á:&Óaú*îÂPú³Í·DÖïzƒˆ¯¢±úhdJÖí
¼]ö’N_¢ñO!{g§a~Ø]za0å,ã'ýƒPy9–XÚÖÅ´œLŸ0å¯ÏÛf dŒ†1V¼gp£ŒÆµzž†$ðê._?Ùß>ü<Æ¯J¨›+hÓFn¨,Ùgg¼ ¡l*Qn&à|`~‚ÿ©gã]ÙSó[¨=}šÅ­ƒp2|Gš;]y¡†Ô¶`A¿ž8§$(˜ÓÞ4I`²]i³—ÚD`cßï–6ÚQŠ{M·šw¶±1{oÁ]Ð¡þLS®ˆk'·”Í°¾ªee…ìM²hÁåèqýªwãcÞœ$áu §Ûn·±aSz-íÔmøhRõØaê5ßýzÍ+°6cO5äË¥¥ ± %BŸžÃ¡E¨)\Æ5Î	‹…šúð÷¡-Ùé2nCÕ–° Óÿ©À_¤±÷Œ*U÷?v4UËG"Óµ'D·17X:§ôá ©˜£ ÷ºžæj´a&ê0}˜ŸB¨áÖ"qÃ¬ÕD×¡»ñ­(¿Ñ8tˆ"*´(‹zÖºGÞ¶¾VYUõ•¨Wó|û¢éÁ;Æ®-ñg"aÑ!…r•‚çK¯B§ÎsZy3ù²
g­;hùÀ¶
ý=ÔÌ3©H[YT]ÜÖÑ>é^·îÑÍ“¿YóÞ=ïUÕ­íoØäm´ãµwž}Í)u°sð&F¡½«Jîy.Þbë_»ÏëÎ>lÁM×0¦q,m¾&¿,Í¶\Mò·72•‘ô·53úúw¿Å¿­ ÚY„æNè„e7ëÃ#þ¡ú_øåëF5¸áÏ˜â	Ë“0	Ç½($£«ÿfÑd§<.^ªFb*C—z>“H§€´EYÐímåôJ	ŸÉä¤µŽ§ÿ®rÍ{ÚKâáð$H¼ô:î‹cíb/H„åY”f0ÿ^2)åß}ßa¨[ú%üwÜ!ß~Oë½SÞML7šwqçS©ÛGü3ïq+Èš¾F—°h©Ã'Ý}š\ùê¿FÊ\Ÿ€85ðþn“:Ý¢0ÝÇëI£<†/Wòoù£axÀT{?^ˆÅo‚^—v†<½úýçiÔŠAÊO¶Q^°è–°¥¶”ÌVm$µz‡,‰™™Y*ëÅDöª^ÎŒ†ÿç¶;
NšlA¦Ý!.z–¾5-»"\Ìºl¯QC+)5™"r$o‘'ƒò©²ž­ÓB.U^YöÅâƒŠ<6&ƒ1Ø’W®S7>ëUÒj›ú7ŽÑ«‡®À×•25´…þK›ccMõYgäü’ïi0©Nˆ.ãUM¦ÕTa0—J÷³5?@$Q­®ÁÆÉsÌm™ø#c¿9—‘ÿ&MiƒeÊejaž»15™¾V@H:=yŠSH;DO‰œá1`—Æn%W¿÷¦Ã ˜@ö~0Õß÷¡BþÜE§ú¾5
œ:.SKË¾+ôsöM/S\¯ý.¶Ö²snC…¬;®Dèg¾>ÎÀ÷þ¼¨Ti"TÂëMbJ±ñ¤ÎHÀ*d­*sÆC´Öí{˜ãªÜ”<dCÐ¥jAxƒˆD¸»¼M>K¾{ÔÆ‰e³ÕËìB'ÖÎamãŽ_0×Ò&=à¶úçŽ‡V6èùŸ>æš¼}Á¾|yûz°åšäËOO¡¡favßÓêŠóyÌ©ûHZcˆXÃl7`¿<Æ#ô:žUáÇ|ú7óì´5Ç£°Ãn‘­Z”þ%c±CnA÷æª—Æ …ú7A 4{Øg!>KW#M•J9\¼Ð¡ö³K!b¤@;níìŠKd$n¨<©Ž&ÅºÐ/ÔêAKy$&%pØw'¥®´_ˆŠâ$÷C[¡¦l÷r½2Ï$g÷G÷±þÀîXÕšÃ¶U4lS\€õéí]wš´¢ˆ]‘ÇOÈÂˆÓÙº´y&•TãìnEßrRrcUâ2Jž®5ý[Ùš˜ÔàPRžÝuÌZk‚WS}}‘ß\+â’+‹šééGé$_ýþ&6#GØ‡=™ã\¦¤žPÍî!áÀ,õF}; [røˆÂ3gÈÊnY”"›óÅtœBU¿ 0q½ÇUïÕÁwJžžîxJv8°oKéá¨rõFûžO<Ü’Š€‡
…ýh:ª,·Ðz«º›’Âq!=rÁÀ	ÙÓ¨ˆR\L–ñ¥`ñ\f
|N(ÒÃ8«òKP%Þ‚X»ºp?ì`î™˜e¾}Å³%Qž”ü™¬¹ŸýöTŸ¢¦èC¤ª±T’÷Ài¼êg89£ÁdÍ˜\qä­<*WÐï{{Z_3d/I¾2þÎÕ²Kõß¾ïv÷÷_învŸlúuâéík)Âd Ž}—Á¥;ÿ/&¼¢1£rh/‘bù¾=ö’pÆ,ó¢x“x™,Šœa©e#$‘5ðžgèi“È§çÆ³M,¤•=››4TýHpÊÐ¹ÕVdróM£Îgá"óuâIºMLÖâ5`R¦ò&Ìø¸ô¨÷ë–3‡ð»Ê7DºUsF$ÚNSáB³êt¡ñ1B±P +lç->R+wV-reñ,¯{+(Ê…,îÛ#ç”çâ©õíô<¾Mö5÷ãòÈš•†iÂ»Š@ˆ9jÈhèe	Å ‘ W÷Í©jJ}CõÔÒS’† r®Í%±Tª¿7çy«à¤|ÖÌª¸Ï/z°(‹SÇò~æp85áÔ³ Nvü9¬Zño.8%ÎÌÛLÖÓ@v†82^v²ž¶r)g•Y÷‘¢«y¶|¬ärËñøQ-’m®3,ŒšzÓ$Ì3d â·¡!£VµÔÍžãµr¯À=J$°­«ÿBéŸbÉ }?ÃBà^¢ÓüÕË²–ÐJ{õöø›ÃÛ¯FÔ—RÌ—Æöyo8y;7~¯þž!Cßág<,o<ìímà%.Öõ ã3ûC \€4?—U;sÚ…õ%L_øó¶ömäï·UÎ(ž„£ƒ·}C¯\±jŒ²Ö=.Ý± qJA70ºûF±aóÖºŠÂ=qù}$<,^ÖçJDY6òt:ð3G·×FÄüÉ}»eqâ—*xÕkî:ØQzºÓ¯Û(Ã1C4lQ›Rµ˜«5h^¼Â%aèt™ÓÊü¼ÝÊàxüœ2Ï9QÇobœÙ¸£´ ÔFy‡ÎWå/Bø²þ8hS³¹ai;7ð%]sk|gÑùÖ£c¡bÞ”¨F˜5ªýÕþä¿@®Î¡È¿%]Ê7À¿ýüŠ`o¿B/’sIÂazžÁŒ²o-Žë½Ãé¬¼ÖuÀ÷Ì`9kÖZ¹,¬ê(Í9³”§®}¿ªz–³ö½*è­Ü‹CftE·[@ÙP?±ZÖœ
ý°K³«±JºVI÷+.®…’ÁeŠäV&s~ëðçiCï;ëOn£#mÚÙžAŠXæœ¨ÆÔ 3¨ŒÂñ”åO!¢FáÕ?1Ø©£¿¹1°ÉŒAF&ÉÕoo"C–bÑóØ ¹dK;³weõ†]–°yQjë®.˜Ù¤pid˜m	ŽqœÅ¥V×çƒÉc‘Ý…¶#æZ§ÀH-ŸÌ²?çœ¾GÅvðâ¥/;=Îäî¸Ò#@tÌhIã“„¦G›$ÄŸrOÂA„¯‚ÀÇÁ—“hVJúeøßé¶K“œ¨°QÍþš^ºtˆÖÇ&E5[J32:ÑÆíÚ„útúÙfË/¨:ú›n«"EÉw;øyÑèÚÉ30ó(ÛxñêŸqºÌ¹ðï$^ýžÑ»ùhUž"C:EãÖYëøäW™“š¡Èé“%»ãS¾Û¦g/ïlùÓ’è°üº#F£¦–_ BªÔ‘q¢6iÕ,Ÿ2f<3'Žœ70Ô¦Ü<×‘C4óS¥t¤]2s‘³0©F¦ô¨'œóc1U3°r9XÅ…n.Ô›ïtÄ-z¥2 D"SÞé™­1ˆô³¯RÞòWæÉiÊ|—GqÕ`¾-À1ò×i€[Ð–bW°îÄ'?…4âæ s#2:±‡:<‹D\!zUUú+Ñ‰
eÐð9:ž-l­W†­ûÄŸ±¶qŠf¾ÙlÂ_/D-$ó~¡g¦:‡k¼ßìF*ÁXDÄÛtI…ùh|GMhõþ¶&Ñ¥2F‰¼žßío=6v[`½®êE`ô0PpS` [˜OeÔªK€ g‘ìéOê1Ðrä¤¦“aôÑß„ˆ Z—æÁ)èpr~“ªxP88¸Ž¸ˆ.`0Ï¯~m)êIŠà\KÇ'ñ—âIQà3xžq¿òî—;œ—òƒèÿ‚'Z¥±Ž„,(6OÃs˜1Î j“G½^8É6Ú“þ@÷»´I<N‹¦RaGÿô‡!,ã9=vøÕÒàdö–W^­\Åé:~S#t)_Td0³Ð5ŒO?K[P6Ç#à'ò¶„ºÎÁ†¿£qiï"w•‘E@ ]Ÿ†#Lõ:
’K­ Ê{@a%ã ú8©!N
þ(u™Å4_vJ¦éôê×$ŠÓù…1ŸÄ®ŒÌ¦‹zŸ²Eu„<ç›3£VqÀÕ‘Åe«þ¢Ï*Gã šËîéYØW.ìÕlì)¡ë’¡ïm=c¥lá€lpÉÞMŠ$÷È;Ì?¨ð©4=wòv•X"Rww}#Œè$ãñVœîA{áf`âCjž ›µÅ„N½´‡õàžO c~	ú2§g¿M“‰'^¦“žŽq‘¦Qé3¼Ñƒa‚ñ4AîªÁ¼e\¬cV¼3•‘27œV±¶ú®uÛdØ;%~" O‘ëiƒä¾=ñÏGïvúMJ¥Z8¥ù¥6f¸~í}xÚð`fã^;nñ+sÒÿœÙ È}åK}%/Ž£¶ín	b¸>Ä+>Ð2¼˜žd´0£}°æáXË ‡¡áþ¬b–‹Bµ˜ð{ˆcÈX„0,¶7¤o9Qs¦&Ñ¾Uþ¾âW®<1šè—·ËL$îŸ³A³N ;Ý$	R*¥ñþs15«Zz“#¸ÎÄ°>àÔ 	!›F»qð&Ä”Eã˜¤áßˆ + ƒ¬³/2¼ñxePJþÈcÃüºlOPƒVã>L&íýgO–É_öŸàü|Bš»Áy›ÜÛ}¤³üô\¨·¿º@,¹¤0
ßêf+\§^?e·¦­e?kµ˜õÏ‹ØØby“02QZ†(Ú…1	osE%¾¼â+JL®~ÇD3 :4*Ñ†ÅnÚd‘kCÐi˜í¨·¯‰úWË“¹ËÀÊGÍÊœÊlV\&TÂu¹ýEö^
jV¬°5O`oŽ§Ã¡µ~®ÜÎåMa…Š¸ƒ¤SD‰v‹š¦^úsu·€fËÞÊnV<Âî[W†ÏÃ¡&5PÎ¢6[:žŸ-Ñ=¶É²šAN-™óßÝ×™øªú-õ/”ßóÖ+ö¿%9QGBõ´â€ö.U=äÊÊ/³Á®–0è¬Ø‡ãY][»{gõ…C€®„Òh¢¨ºX~ª”Uœyý²®ŠY›1§×k@pŒÈ]gbŒ6šD§g‹:z'O(žRWÖÊ§›ÿ².s®w—uüuî3‰Ô^•,¾üÌ ¡œ‡;»ÏŸv¯þóê?öÈÖ6yº÷dç™žv{®1Ã½kQ-Áq7/¶Nñ_€þæ¿¬…w‚ÁËµÉù2MT`3ü¼ô‚c†ŒS:ßò­µû“ó—øŸ$à^”½ÃøHz[T€NÙ	 wë˜àè‹l3…2E1Rø[_D
‰æ0WÑèÔL£“ÞCy\³-Z0RÌÑœÙ\_ž^pÞ¢/TLëJñ”¤ÆÇw=€o|PP˜ èrî¨¯½G_­ò[žéîô4ÿ¢$á ¨@˜ìÇÀ½{ØÇ-ñ•©‘Aˆ1›(E$« ( ¶•Å­,!ƒ$µÒ×ï˜Ê6®ŠŽ>’c5bïðÔ&NR	`Ëá*?Ÿ¸å¸:1ðíúpúU¦<—Ã*"/cXô4ÃX¢{Ôel’èdºÑØµ¯Ó&qòQ8j½AîUà”¾%¬—Òi¢Åvc¶QÚ©)É8…RÖu¸)G]ëzI±
ˆô*ž-Ëu¢VW])X1¨¯Jd¡ønR>ì×Å°_©ÃZwïžþ]Íô(_aÁŽhrÈhÂÆ®.~oûðh›|ÿüÙÑöù¿‘õÕõûnê¹Èºhü:­óB‡Ï6õ^é}X÷|•£x°Ìv)xQƒój?ÏaFÖ”\ýŸ,ŒÒ*F¹@ÃZdù¡–N­`Òxh¡·Ù.:7‹qPïYø–ÖŽò ˆ’i2dã^@ÿÔº%jýâ]U`(Â¹k¤ŒÊÛ{i½c0îÿ›X2]m«¯œ*¨Ó,Hñøpz2Š2ñ@Þí÷q¯.+”sòé¨úÉ‚öUŒ@u:{ÅÄC”ž„?O# ¥¯yŽ1;Fê T>–rBõØÛí6o¼ÌA@µ;¬XK[c÷]›¦º+uwôùÁÓÙ6îÂìûI/Ò§¸O1æÞ„·—Ê{[ÚDŠGô&²þ›É‘ÑG¸ZDÎžçRŠ`ÊÛg©¥5U—d5e¢Á´r<ë(öRçUF½
Û ßoBÅmÄšjÜ¬²&¥Šœ¿]Aìk#ß+ËäÃã»L%’«?¸=I*zøÊ‹ð€éÚ šZ3	ê@=Ôz@×JG>c“í? Iã<C‰›Z}±ô<½6÷Å8ÅôF6Ô’:„ña1¬`ŒBbÌ¸^â,d?))ö–Y+7%j3MÚ7G‹á449}„àÀ¹Å®p¡GR®0ÿzö—%û›R‰k4kþ5l#Nñ†H5s„=”Ñ¿1¾…[Kmf(sÔ¬"@ªæY—E7w 	ƒÚ÷EÉMQK¥¼Àw¿r$Ý;ÕÓg?Âöc	ã/7ˆ½±Cæ9sE²c†òM´´d“jÈÃƒé˜YGqE,îöGÑø±TáÇ(|+ÊîáÿCžÑtŒOùÏÇQ?è‡éÃõsQsÅ=Å^¦½ˆÚ wÇÓ`Xžæféw:mi*iï,áàß¥QzÈ¾¸T–‚,®ÿí*Õz[à±&ûËT×caÈ[L‡Ú­\ü„›N¦)šìM’n]V·Þg<|. úí¥ü(î…ªþ0<¤9t^ê
ÚÙ×Ìð´¬ðxD§NBržNán^ý3PÀ_Õhè½˜Õ'B4ŒY*e'ƒ¿î=c¨&Íí©áZ¿Â©eJGi>Ij&,iT[™óÄÆWÚ…ùŠ>H‹ÔstÎtlÝ2Š¸.ß0ÍÉ¯ž‡bå1UE²k!À™”ƒr×ç.öÿÛ­øíX6ßÒ…JbùñàŒƒ„ƒ“Ž»Òcf¾¿úÍÊwHŠ¼wE'ùïJeª›yÐqŠ[±…Ðì»tF©$°ÑÊ
iµZÔ8‰‡!>8ì§Ì«(%¿Áï¢ºì,-¯YÔÂJhÖ›Rvx8´¿ìØíÅaÚ!›ÒA|L1eÂOÏáŸ}†7Ù÷cvHsÔ!i†õ2É6:$à‰4È/yLd€ÞÄQrì»¡ô	uQ§I×žOâ$#HR)FÕ/£©YyHŽi²4:éüŸêr1øòŸ.;¶ía+ÌVõ8ƒ¤wv&£ed”ó/`é0©Ù`ŒoÃ Ó¤`´Ù¶üÜòÛ²F¸YOÖîÑ?ö¿j|ÇhýqùOÜ,EÌÚMS©óCé¥ï¢ìw6aŸö¦iÐøf †ø®I[È#&á)…4âô…º¼iÞö4Ì¶"8¢ ¤	SO`ºI30'é³Ä+ÓÀ¾¢>
·XUáðLÖgËsVAïc¸[8‰¼ÕŸIãhuµCÿ'8aV?”ë³Ž-µûÑ`€þÆÐh7ÈÎÚÁIÚÑ ¿¿EÒâS¥åVð.-{a4læÝ­& ôUò%¹ŸÿgýîÒæ`½ðµF€/Ÿ5EgKdƒ¬‘NÞ9V½”ö|¼Cˆ>ˆß¦ìlvAhÊ‚«9fÔHëø½/|êê½j‹µôÎšÍ€^IE ¡ÇÄ¾G÷‚^”p‡Fq³CËbß…iîB³ì¼n­\Lcò$!UªìØ„c€²¢1õVB“Wæ¯ŒÆœLÃq/`©ùÐø0ï¡´Zm?ïk£}Œ£¾(fœ7ä{N«†ÉÞÉOlÏ‘1mJ§:mOyF4:ûoJÍih¯Ø£5Ÿ!¯¿Ó_ªÌ¤fA4LI^—²ZûÆ%á1Éâ)G^Ž‘dc¹³³¹[|'…Þ>ž0Ô´š‘‡R37mþ«@¸š©Àù	Dð‹Œ±¾QŽI9òî)µ#€ÐH¿(­Ë[”c¤=5óÝÊ‚1&X&ÒW£QåÐÞÃ8É¡=ßoõkXÇj¹!ÝÇn6…Iã$ø‰µé×Øà®º«´C˜¦ß¸Cê °Iw—ä^îKÕi7m›ûJ›¯½Ú<PÚ rói´¶ª¶º·Z9±ZÿÅY0ÄýâÇ÷eÞªZ?à²ñ’PÊ#îMÌ¾î#Øíô•„›xÃ¾“/ßT½z¨~‰>ÅÀ:ã
Húo0ÄÀ8	çªLDîv£MÙ8
Á·~$ÍÍx&½__pVM¥¹ÀIçuh¥#Éð‹¬#Êÿ`¨¾=™¦gJv¶-;ýŽ€,5†ÀjÏ1ç&^Ñe¢ð+‚óüò‹wˆ®ñïÈèr£¾ñ´Ñ3´ãé!\dxDÚöûgñ¸ÜÁ¿£=†#Ò‡(õë[Gç¥¶½38)ø:oŽ;æð|e¥n0(ITv¬ØëäUpÈ¤›5W—ÚYü5Ü›AŠlÄŸKR†¶q
ÒhØ\Sð;è¯{Ñ$*3æWEƒÄå[(ÿœ¢]ÆkÍBÕdIíüÔ”:Úk†¯ß€âYê£Ò7ˆ±Eû§871´^ÙÙ £i„M–<¦³S~Þð"·rKlí•IQ³ŒÊ
Êî¼ñúªÚ«¯¯Zà X–\…ž•a†èq>üt¯~…ãU€-íQ$Ì÷½¶´ ™R%£¥Š@I;%Ê*W(]þ®Àþ•š{	ÜÕbXé;JÈVÙNÁ-HüLŽ<Å_â_Î‰3DJ9îer\â”—,½`Lð¤x 4”V‘p3JQtÇHA,:õÓŠÑ'2£¦‹ŒŽ0M/;O;Ò—eÃì[Æ=}'|P%I `Ÿ“
Ÿ´eÌ¶„}¶ƒ~¿ü½vCÐïí]U›ÐlIìŒ4r±TMÂ–Šå«eD5ì[$>š² žs;‰ß*+âù¬Ñ…Ië3
uÛ2%ü4~+0pPèpÚÓf!õ«5”Ûƒ‰»1wGÞ­ÝWÎþHKçiíŠV‚!ªØ`^F:AÃñg¥Á7šÝ¥÷GAÖL˜(ÝBƒ[j§‡]ù%õƒiri¹Q¾a¬d`ùâuÅg¾Zñ‘MJ¾%°GEI¡:*«„Ž<µ²ö$JxV%¾z¡>+þÁÞÓíÃ6àï—›{»Û›;Ý§´L•»O»/w»G;›ÏŸvÅåÜ½úGƒb÷¦ønŒA>‘Qˆ¿™.'
)¢gê¤•8ÛŸ/Lºß¸ø¦oF•Tü'ú›Œ*$”VBÒdþü‚CAB¾‘Ÿ %˜ì¾VZ‹±ëËBØ1ŽK§•òqõ_™ß-s»ZeœZÝ´å?)Ýòõ*ßŠI–ª²,çwx:FY93Æ²—âÚÈ5”ÀÂþí³[%ðá/ë´B‚á*Eú…à"ÿÀÎ¢ã§¥š×®dwT6=68Šye•å&Ú8h+ÌäN¡ý‘tNeU˜{“DY¸C‘Bu9—j<rbÞG5ív[ `ƒŽ¥ý{!%ñsÞ9¤»Îxa³ûtûÙV÷`gïewsoûp¹Ø…ei*ÆuÔùçsÈ÷07|àì£ÿ²¸iE@FÕu¹x§\šø«Üyž›“w˜ð+ÃUã€ã…“5³ìq›>qlŸ÷¨† i…0T%f- ²r•¨Ñ[RN¹º-ÄòDóâ\")¡ØàV“¢¢îQ8TÖ.jPá»¨²¿ówå×è¼øm+ÂxO(i&íŠÚøžªº`óº‚†™¼º}‘0%Ø%¡$wÞCI,…%nIê•²ÛÿˆËýªl¬TÿˆGÔê5?'ÕÚ‚#ÀZ;À¿ƒ<C«éÄVñ1úçuá¦ñ#J'µ\ÍƒÛK´RUÜi0ºÅ”]y=ÄûÛK®þ‰®öÉ„ ©rq?òkFk—®^qÃÊlåÛ8yž…TÞøûÓÃ¿·§j}~JãñË,~IjÊðºôM¥ýI¿V›ã7/A|)Âæ”&À­¼ÿ|=¢·eåZIÞKísi.Ýªc¾M¢,.,´òJtù²èïåí‹ü1	•:;‡{‡”æÀ§t2Œ0ZlcéxõÅeû|˜ž¿ªŸã™ôü½úo #„=„âÁR‘¡‹Å`1ÞuÂép6ÜÅù¶+îHj+_’ïmÞüËa)a7ÍõÓø[õÜéwÊV·eë²í·gëÛ•uÕVFñ,´âÓÃ<ÜÊÙº§åLîôU±šaNŒ!Áè-QŸ+0àÀ¸¢?aŸáSJp
zª­[™ÏD6/P­*F.%‰8ÉV.^VÑeÓ
4ìGaûjDñåWFƒsÌ;V¶ú0f•{œ†ÃA‹>ÿ"ØÐOÔŽ*_ˆrL%ƒ—Š¡!³òØ—Eº›t{Êöe[ÕEoE!b­öwÈfôSË%©D:LGJ¤Ãá©ôñ®öZ¨ÁïvI&ót½›^n¡ß¨lÎ¤Û#™rÉÕ‘†S,]
$çÀ»Ç)Ù†§Ly¦€yÙÞÆb¥}c¢›‡ÑîG¿–;ÿäÜµb=tÁEå6~ÊÞ!?³øÆw\eW]³ð²I‘êœzc !À÷êã…„Ä—GHŸ7Ø²îk áàvŠÜŸGça¿¹¾ÔNBêŒÕlP"¼Ü¨D'ùX[ ù¼Ð´¬ á½)§-Q4÷yçkøCxáÓn?n9è»ÊkQÙ¸!>2P˜ùäÿ?   ÿÿ *}5cxœìZ[Û6~Ï¯`„ °Û‘oÉlÒ©ÇÅìd³Û‡m“´À"(Z¢Çl$Q!©»†L±Å>ôqÁü±=¤n”¬›í™}*d¬Ë9<7~çˆX‰;Ä^Ùköc
äxXˆ°OÎ-IVÒ~±òÐ‚Ò†ŽçÌs‘¾/<,‰ýj4*qAèúÚøDrêˆd{—‘~¾¥+âö&ý'¡2ô¬u‚¬«¿-
2T’˜l§C—Þæ7
—ÉErµ~…ÞROr&ÐWÃ”ï^15›ßØwK*	š3îžüItFˆ³(p‰«µíS$–Øew¶ðë­í—†ÞÕ–ƒ—µá*l†æs>£(	w° Lë|¦ˆEA‚ISm\‚®ˆøQC-UÖó†S©ÿl‡yÂ#ß=Ë/_¢ÙåÀ	ÈLoI9VÞÌeÉóžæE`a, ˆ§H²Ð'È]ƒØk}Ã0ÍK§OA%ç›ñëbˆKâÐ Œd‰R®ÃÄež:ú–àÂÏ­¿FÂÁ…Œ£+Î|&?A÷¿ßÿ›!¡÷Ì£•8d0”9Ýb/ñ„¶ÆÂýmé\.qpïôHÏ ò}öv$æ7D4£~™Ú0è½ˆ<Fâ…œ®í	Øb96Þé¨2œ'F8C4ç¡éDâ,[ñ%W!81/b/€‡v•”6A’9…ERe}aÕû©¸RõÂ²Öw I§ìÊÄÌÄ9X­Â»Xúo&AÉØ„ƒu›¯Ž³öJÄ‰@ŸV%i ƒuØ‚æäD\0n‡ŒB4ó¢§ÊY|ÊBÅ01½|­Ùæ*£	”ØU Þß¯Ç§hˆ®¯^õ§Ã˜¤…“¢°f	‡3¤.;RÂ$!\UÓARÔ1ô ¡'$–‘èyï÷ÿ¼<Øá_lV½â0U YÇà¹"`˜ÝšÅ<ÎPz§kô0 vqÎ ½Ó™öè¯%É­ÿc$sruäkãýö«?C¸”;•=ïÿKt_Èk¤QB›( _"û@|öz±µ{z¥×ó©?“uêêmÑóÛòzžäÙ.¿Áú»˜½.T+/wQû<¬YXÚásøÎn	_xð{I]XýHóˆ1}À¸=èn:è‰{ÍîÄÀ#Á\¢óós4BßL_–€nk•`xV4¼èTreX8æáÝÄåÂN¡õ	–‘”ë”Êtaj:ô%‚Ô² (>h©®:ÊK1.[|¼²ïlßEþÊÆ‘d;‚].an\X·J,ø¥²w˜àk~"¤Ø°·‡UrÔê€µ W+1¼òp õKp9¸fŠæ‡˜‡Æj»…BÝTO‚—îpëY—	‰¬~›uJQÜGg¾Ï¬Ò6S‰ç©È“IøB]æáP„ÚóP;¥¶ß1òT.	vKK"Í¯ÃWiŠµç»KC³ü8…«Ÿ«KTåóNÅi*
¯J* aaU¬ uåœ€¸éP.÷#L+´ý)?@`€®dJØo!)ÑÕ¾¤f
°foèýoœbq—0¾?kv96ûßn‰‡zoßüÔ?„l\j«Ú—ð"Ùâö¥{ƒå¡æâôf)­ÙOØƒ²þÝ;Ò.ØR¹ZþRÑ‹‡î|¡ª	V5ùñª½ã÷¿C‚;&¦OHç}A>¨Q$ÁÝÙÎÜY¸»“Ô›ºvÚœ¹kS^H­qì5J~”2XfýØ->qiäW(PÜÇcÅîNuWEm*´ÍCHä¢s;‘Hzýokß[…WÝ@ã·Îÿ×Mïû /@	0«B£=M÷Ou¯×G_£qbLÎeor‚¬‘ÕÀÊÅë£XØ}xHÀ¦k`Œ>=Û(e¶ö³Rý€‡ÛOõÔT¼ƒ=Ï…Ýø¼2vÀÖ–ò[ê£i>×óçµoÇÅvlsåÜ·O*9‘* ±°?UÞG1LÕ¬ØQ@÷{W©¬®c´BøTß‚hÙ~ÚÈ‰%² Ý8AµjXKÎÌú´P‚ÀþÏ¸°Nj9äÆ~þ©Ÿ3¡ùLNk©vÊ´xT¯ôŒ'´¿Ëc*ÝêÔ’¥ÈšT¢‰Èª}ÚÙœj¨™Uq	s3Ì¯!•‰rjÀLƒ¡ÕPQôãÔ½«F¥rKñÐ3rUrýj·Á]gšûs€ly|©¨›$®q´õ¾PÅ_®g=‡ªºÁ|*ÝYÕÂÔ@D¥Èíàªê ¼®Ýy3½ÒU¬xÖNÜ&|
rén™T#éÕf:XÔ­6ËZ+J³(®òu«Dò(pÀI=øq<Ñ ¢–³¤ÒS]SUºª“±«±ê9´š*Eä‡xÕP]2žÚ¥XÍw°Àü)­5Ó¢,«í²uJãó×'“‰œÉ¶uÆ¤Ì8h¶æ§D4QD#³/Y,ÓÅw‹Y¨a®R„þPùhY5é‡<ôR¯ë¶î,ùÓÎK^Ò]8˜¸ÞÛÈÛ»*&Êß& h
µRChá‘¢’ø¢Ø\ÙãÁicUq²Ç$U_*ì‘BòïX—l BÊže[êhÀKõÃàFƒž5,ÎØ™oØ:¡©E¢= Ÿqòã7ÊÍN3·¾©Ñ[\eÇ°Ú¨øÛp›g¨Ô9m•®ÅºmžÄòþ?¹;¡Âz\_¶¾°)Ô'ÍŽl+Ô(·¤3·à€úÊÆaä¨K(?Û­Ø:ÎGPJòû?˜Ë xFñ÷´ Aü)Ž5óhsÈôÂ#\^Rîx$=»rº-ŸWÙ¡jÜÔhð\£SZóbÖ";WÄ]²<MvCêŒ˜ŠÚ[5;L¾Çé°=t3Úo«]~Îl“ô¤M+8JN-æãØ¡Ð+|(Ktõî;®¿A=ŠbÇŽ†ÇGlì¿€éb]ÞçË-ˆí¸øI}øz„B}³Ð©û<zg/¨lÁ›¶øcÞ•Of'$ôïô°ÃÏê£·î62ëÇY!k[²æH;ïu9JTŸ¶®q(dUëÒ‘h.ƒKåƒš¦9²Ú¡²ßôMñ£Z¡ñd4¨ncšƒ.P/×°ßj“˜Ì¢[U¹ú€K¦þ×íúk@àŸpì¹ºLÒºÇßã³oíV›Ý"jó6¥ÎÂé±„Ži§Ç‰üH²eàæ Ñ¶±5Û£d?ÑÊGâv©J.µµ'#Õ×n—¸Û
€HvßÞZ!Ê§û-CUd!‰“ÊµÚª“Ó<Ó­,vGÜã¥müaŽé<’’µA_5ôç	ÑÐ>ÈM©óù|ÓS	´SÌ=-Ø¶IBA®ðZå×x÷m×7æ'–öš-§1>Ãt%²Û›]’LÛ»T¨cîù&·h:£êM#µ¬‹o7»»@'ƒ@õ«6Ïn/Ÿ¡¬ÝÑ?ßíOrfÀ‹vM‡ñk³Uå7Ñ|lëå‡-†÷é‘4õ”P¾‘ ¼dVÍ»–e9pÉ«›½a¤æ99¶×¥2>K›˜€é/ºÿÃÅ'Æ96L¨ÒÃ$\ž>|u>Ùš–ÍTh+Ù“þÅìl%ôŒ¶¾CÄWå×<©<›Uù»ÑÄêHFùP²>ÃÖtD.;³™ßÏ~ÂÄÛ'ÿ  ÿÿ UzU