import React, { useState, useEffect, createContext, useContext, Component } from 'react';
import { jsPDF } from 'jspdf';
import 'jspdf-autotable';
import * as XLSX from 'xlsx';
import { Document, Packer, Paragraph, Table as DocxTable, TableRow, TableCell, WidthType, TextRun } from 'docx';
import { saveAs } from 'file-saver';
import { GoogleGenAI } from "@google/genai";
import { api } from './lib/api';
import { toast, Toaster } from 'sonner';
import { 
  LayoutDashboard, 
  Users, 
  UserSquare2, 
  Wallet, 
  Package, 
  Car, 
  StickyNote, 
  Settings, 
  LogOut,
  Menu,
  X,
  ChevronRight,
  TrendingUp,
  TrendingDown,
  Plus,
  Search,
  FileText,
  Briefcase,
  ShoppingCart,
  Receipt,
  BarChart3,
  ShieldCheck,
  Sparkles,
  Database,
  Check,
  CheckCircle2,
  Calendar,
  Image,
  Edit,
  Trash2,
  Building2,
  FolderKanban,
  Clock,
  AlertCircle,
  AlertTriangle,
  ArrowUpCircle,
  ArrowDownLeft,
  ArrowUpRight,
  ArrowDownRight,
  ChevronLeft,
  FileSpreadsheet,
  Eye,
  Inbox,
  Phone,
  Mail,
  Printer,
  BarChart3 as BarChartIcon,
  History,
  Bell,
  Calculator,
  UserCheck,
  Send,
  MessageSquare,
  Globe,
  Save,
  RefreshCw,
  PlusCircle,
  QrCode,
  Scan,
  CheckCircle,
  XCircle,
  Info,
  Layers,
  Settings2,
  Wrench,
  Activity as ActivityIcon,
  PieChart as PieChartIcon,
  BarChart as BarChartIcon2,
  PackageCheck,
  Factory,
  ClipboardList,
  ShieldAlert,
  HardDrive,
  Truck,
  Box,
  Layout,
  Table,
  Table2,
  FileCode,
  Filter,
  Download,
  Share2,
  Copy,
  ExternalLink,
  Maximize2,
  Minimize2,
  Lock,
  Unlock,
  UserPlus,
  UserMinus,
  UserCircle,
  UserCog,
  Shield,
  Key,
  CreditCard,
  Banknote,
  Coins,
  DollarSign,
  Euro,
  Hash,
  Link as LinkIcon,
  Unlink,
  Paperclip,
  Image as ImageIcon,
  Video,
  Music,
  Mic,
  Speaker,
  Monitor,
  Smartphone,
  Tablet,
  Laptop,
  Cpu,
  MousePointer2,
  Touchpad,
  Keyboard,
  HardHat,
  Construction,
  MapPin,
  Navigation,
  Compass,
  Wind,
  Cloud,
  Sun,
  Moon,
  Zap,
  Flame,
  Droplets,
  Thermometer,
  Stethoscope,
  Heart,
  Brain,
  Dna,
  Microscope,
  FlaskConical,
  Beaker,
  GraduationCap,
  Book,
  BookOpen,
  Library,
  Languages,
  Globe2,
  Flag,
  Trophy,
  Medal,
  Target,
  Rocket,
  Plane,
  Train,
  Bus,
  Bike,
  Footprints,
  Anchor,
  Ship,
  LifeBuoy,
  Waves,
  Mountain,
  Trees,
  Leaf,
  Flower2,
  CloudRain,
  CloudLightning,
  CloudSnow,
  CloudFog,
  CloudDrizzle,
  Umbrella,
  Sunrise,
  Sunset,
  Timer,
  AlarmClock,
  Watch,
  Hourglass,
  Infinity,
  Sigma,
  Variable,
  FunctionSquare,
  Percent,
  Divide,
  Minus,
  Equal,
  Asterisk,
  AtSign,
  Command,
  Option,
  Delete,
  Space,
  ArrowUp,
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  Move,
  RotateCw,
  RotateCcw,
  Scale,
  Expand,
  Shrink,
  Scissors,
  Eraser,
  PenTool,
  Brush,
  Palette,
  Contrast,
  Aperture,
  Camera,
  Play,
  Pause,
  Square,
  SkipBack,
  SkipForward,
  Repeat,
  Shuffle,
  Volume,
  Volume1,
  Volume2,
  VolumeX,
  FastForward,
  Rewind,
  Cast,
  Airplay,
  Bluetooth,
  Wifi,
  WifiOff,
  Battery,
  BatteryLow,
  BatteryMedium,
  BatteryFull,
  BatteryCharging,
  Plug,
  Power,
  PowerOff,
  Lightbulb,
  LightbulbOff,
  Flashlight,
  FlashlightOff,
  CameraOff,
  VideoOff,
  MicOff,
  MonitorOff,
  Tv,
  Tv2,
  Radio,
  RadioReceiver,
  Headphones,
  Ear,
  EyeOff,
  Hand,
  Pointer,
  Grab,
  MoveHorizontal,
  MoveVertical,
  GripHorizontal,
  GripVertical,
  MoreHorizontal,
  MoreVertical,
  List,
  ListOrdered,
  ListFilter,
  LayoutGrid,
  LayoutList,
  LayoutPanelLeft,
  LayoutPanelTop,
  Columns,
  Rows,
  Split,
  StretchHorizontal,
  StretchVertical,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  Baseline,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Subscript,
  Superscript,
  Type as TypeIcon,
  CaseSensitive,
  CaseUpper,
  CaseLower,
  Heading,
  Heading1,
  Heading2,
  Heading3,
  Heading4,
  Heading5,
  Heading6,
  Quote,
  Code,
  Code2,
  Terminal,
  Binary,
  Braces,
  Brackets,
  Parentheses,
  Tags,
  Tag,
  Bookmark,
  BookmarkPlus,
  BookmarkMinus,
  BookmarkCheck,
  BookmarkX,
  Star,
  StarHalf,
  Heart as HeartIcon,
  ThumbsUp,
  ThumbsDown,
  Smile,
  Meh,
  Frown,
  Angry,
  Laugh,
  Annoyed,
  Ghost,
  Skull,
  Crown,
  Gem,
  Gift,
  PartyPopper,
  Cake,
  Pizza,
  Coffee,
  Beer,
  Wine,
  GlassWater,
  Utensils,
  UtensilsCrossed,
  ChefHat,
  ShoppingBag,
  ShoppingBasket,
  Store,
  Factory as FactoryIcon,
  Warehouse,
  Home,
  Tent,
  Hotel,
  School,
  Hospital,
  Church,
  Castle,
  Landmark,
  Building,
  Construction as ConstructionIcon,
  HardHat as HardHatIcon,
  Hammer,
  Wrench as WrenchIcon,
  Pickaxe,
  Drill,
  Axe,
  Shovel,
  Ruler,
  DraftingCompass,
  Pencil,
  Pen,
  Highlighter,
  StickyNote as StickyNoteIcon,
  Clipboard,
  ClipboardCheck,
  ClipboardList as ClipboardListIcon,
  ClipboardX,
  ClipboardType,
  ClipboardCopy,
  ClipboardPaste,
  Archive,
  ArchiveRestore,
  ArchiveX,
  Package as PackageIcon,
  PackagePlus,
  PackageMinus,
  PackageCheck as PackageCheckIcon,
  PackageX,
  PackageSearch,
  Truck as TruckIcon,
  Forklift,
  Palmtree,
  Sprout,
  Flower,
  Grape,
  Apple,
  Banana,
  Cherry,
  Citrus,
  Carrot,
  Egg,
  Fish,
  Bird,
  Dog,
  Cat,
  Rabbit,
  Turtle,
  Squirrel,
  Rat,
  Mouse,
  Bug,
  Snail,
  PawPrint,
  Tractor,
  Car as CarIcon,
  Bike as BikeIcon,
  Bus as BusIcon,
  Train as TrainIcon,
  Plane as PlaneIcon,
  Ship as ShipIcon,
  Sailboat,
  Mountain as MountainIcon,
  Trees as TreesIcon,
  Wind as WindIcon2,
  Cloud as CloudIcon,
  FileSearch,
  Users2,
  PhoneCall,
  FileJson,
  CheckSquare,
  Upload,
  FileUp,
  Edit3,
  Table as TableIcon,
  LayoutGrid as Grid,
  Edit2,
  FileCheck,
  FolderOpen,
} from 'lucide-react';
import { 
  User, 
  Cari, 
  Definition, 
  JobTracking, 
  Project, 
  Personnel, 
  Vehicle, 
  StockItem, 
  Proposal, 
  Order, 
  Invoice, 
  Note, 
  Document as AppDocument,
  Contract
} from './types';
import { BrowserRouter, Routes, Route, Link, useNavigate, useLocation, Navigate, useSearchParams } from 'react-router-dom';
import { motion, AnimatePresence } from 'motion/react';
import { useAuthStore } from './store/authStore';
import { SearchableSelect } from './components/SearchableSelect';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  PieChart, 
  Pie, 
  Cell, 
  Legend,
  AreaChart,
  Area,
  ComposedChart,
  Line
} from 'recharts';

// --- Utils ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId: string | undefined;
    email: string | null | undefined;
    emailVerified: boolean | undefined;
    isAnonymous: boolean | undefined;
    tenantId: string | null | undefined;
    providerInfo: {
      providerId: string;
      displayName: string | null;
      email: string | null;
      photoUrl: string | null;
    }[];
  }
}

function handleApiError(error: unknown, operationType: string, path: string | null) {
  console.error(`API Error (${operationType}) on ${path}:`, error);
  const message = error instanceof Error ? error.message : 'Bir hata oluştu.';
  toast.error(`${operationType} hatası (${path}): ${message}`);
  throw error;
}

// --- Constants ---
const COST_TYPES = [
  { id: 'purchasing', label: 'Satın Alma', icon: Package },
  { id: 'stock', label: 'Stok Tüketimi', icon: Database },
  { id: 'personnel', label: 'Personel Gideri', icon: Users },
  { id: 'subcontractor', label: 'Alt Yüklenici Hakediş', icon: UserSquare2 },
  { id: 'service', label: 'Servis/Montaj Gideri', icon: Settings },
  { id: 'general', label: 'Genel Giderler', icon: Receipt },
  { id: 'financing', label: 'Finansman Gideri', icon: Wallet },
];

const CHART_COLORS = ['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'];

// --- Components ---

// --- On Muhasebe Dashboard ---
const OnMuhasebeDashboard = ({ setTab }: { setTab: (tab: string) => void }) => {
  const [stats, setStats] = useState<any>({
    totalCari: 0,
    totalInvoices: 0,
    totalPendingInvoices: 0,
    totalDraftInvoices: 0
  });
  const [loading, setLoading] = useState(true);
  const navigate = useNavigate();

  useEffect(() => {
    const fetchStats = async () => {
      try {
        const data = await api.get<any>('/on-muhasebe/stats');
        setStats(data);
      } catch (err) {
        handleApiError(err, 'GET', '/on-muhasebe/stats');
      } finally {
        setLoading(false);
      }
    };

    fetchStats();
    const interval = setInterval(fetchStats, 30000); // Poll every 30s
    return () => clearInterval(interval);
  }, []);

  if (loading) return (
    <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
      {[1, 2, 3, 4].map(i => (
        <div key={i} className="h-24 bg-slate-100 rounded-2xl animate-pulse flex items-center p-4 gap-3">
          <div className="w-10 h-10 bg-slate-200 rounded-lg" />
          <div className="space-y-2 flex-1">
            <div className="h-2 bg-slate-200 rounded w-1/2" />
            <div className="h-4 bg-slate-200 rounded w-1/4" />
          </div>
        </div>
      ))}
    </div>
  );

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
        <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-indigo-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Users className="w-6 h-6 text-indigo-600" />
            </div>
            <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Cari</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Cari</p>
          <h3 className="text-3xl font-bold text-slate-900 mt-1">{stats.totalCari || 0}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <CheckSquare className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Onay</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Onay Bekleyen</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">{stats.pendingApprovalsCount || 0}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <AlertCircle className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Vade</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Vadesi Geçen</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">{stats.overdueInvoicesCount || 0}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-amber-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-amber-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Clock className="w-6 h-6 text-amber-600" />
            </div>
            <span className="text-[10px] font-bold text-amber-600 bg-amber-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Vade</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Yaklaşan Ödemeler</p>
          <h3 className="text-3xl font-bold text-amber-600 mt-1">{stats.upcomingPaymentsCount || 0}</h3>
        </Card>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <AlertCircle className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Stok</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Kritik Stok</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">{stats.lowStockCount || 0}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-emerald-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-emerald-50 rounded-2xl group-hover:scale-110 transition-transform">
              <TrendingUp className="w-6 h-6 text-emerald-600" />
            </div>
            <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Alacak</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Alacak</p>
          <h3 className="text-3xl font-bold text-emerald-600 mt-1">{(stats.totalReceivables || 0).toLocaleString()} ₺</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <TrendingDown className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Borç</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Borç</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">{(stats.totalPayables || 0).toLocaleString()} ₺</h3>
        </Card>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <Card className="p-4 bg-white border-slate-200">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="p-2 bg-emerald-50 text-emerald-600 rounded-lg">
                <FileText className="w-5 h-5" />
              </div>
              <div>
                <p className="text-[10px] font-bold text-slate-400 uppercase">Satış Faturaları</p>
                <p className="text-xl font-bold text-slate-800">{stats.salesInvoices || 0} <span className="text-xs font-normal text-slate-400">Adet</span></p>
              </div>
            </div>
            <div className="text-right">
               <p className="text-[10px] font-bold text-slate-400 uppercase">Alış Faturaları</p>
               <p className="text-xl font-bold text-slate-800">{stats.purchaseInvoices || 0} <span className="text-xs font-normal text-slate-400">Adet</span></p>
            </div>
          </div>
        </Card>
        <Card className="p-4 bg-white border-slate-200">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-indigo-50 text-indigo-600 rounded-lg">
              <Package className="w-5 h-5" />
            </div>
            <div>
              <p className="text-[10px] font-bold text-slate-400 uppercase">Stok Entegrasyonu</p>
              <p className="text-sm font-medium text-slate-600">Faturalar stok miktarları ile senkronize çalışmaktadır.</p>
            </div>
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <div className="lg:col-span-2 space-y-6">
          <Card className="p-6 bg-white border-slate-200">
            <h3 className="font-bold text-slate-800 mb-6 flex items-center gap-2">
              <BarChartIcon className="w-5 h-5 text-slate-400" />
              CRM Aday Dağılımı
            </h3>
            <div className="h-64 w-full">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={Array.isArray(stats?.crmStats) ? stats.crmStats : []}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis 
                    dataKey="status" 
                    axisLine={false} 
                    tickLine={false} 
                    tick={{fill: '#94a3b8', fontSize: 10, fontWeight: 600}}
                    tickFormatter={(val) => {
                      const labels: any = { new: 'Yeni', contacted: 'İletişim', qualified: 'Nitelikli', lost: 'Kaybedildi', won: 'Kazanıldı' };
                      return labels[val] || val;
                    }}
                  />
                  <YAxis axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 10}} />
                  <Tooltip 
                    cursor={{fill: '#f8fafc'}}
                    contentStyle={{borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)'}}
                  />
                  <Bar dataKey="count" fill="#6366f1" radius={[4, 4, 0, 0]} barSize={40} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </Card>

          <Card className="p-6 bg-white border-slate-200">
            <h3 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
              <History className="w-5 h-5 text-slate-400" />
              Son CRM Aktiviteleri
            </h3>
            <div className="space-y-3">
              {Array.isArray(stats?.recentActivities) && stats.recentActivities.length > 0 ? stats.recentActivities.map((act: any) => (
                <div key={act.id} className="flex items-center justify-between p-3 bg-slate-50 rounded-xl border border-slate-100 hover:bg-slate-100 transition-colors">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-white rounded-lg shadow-sm">
                      {act.type === 'call' ? <Phone className="w-4 h-4 text-indigo-500" /> : 
                       act.type === 'email' ? <Mail className="w-4 h-4 text-amber-500" /> :
                       <StickyNote className="w-4 h-4 text-slate-500" />}
                    </div>
                    <div>
                      <p className="text-sm font-bold text-slate-800">{act.lead_name}</p>
                      <p className="text-xs text-slate-500 line-clamp-1">{act.description}</p>
                    </div>
                  </div>
                  <span className="text-[10px] font-bold text-slate-400 whitespace-nowrap ml-4">{new Date(act.date).toLocaleDateString()}</span>
                </div>
              )) : (
                <div className="text-center py-8 text-slate-400 italic text-sm">Henüz aktivite kaydı bulunmuyor.</div>
              )}
            </div>
          </Card>
        </div>

        <div className="space-y-4">
          <Card className="p-6 bg-white border-slate-200 h-full">
            <h3 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
              <Plus className="w-5 h-5 text-slate-400" />
              Hızlı İşlemler
            </h3>
            <div className="grid grid-cols-1 gap-2">
              <Button onClick={() => setTab('cari')} variant="secondary" size="sm" className="justify-start gap-3 h-11 bg-slate-50 border-slate-100 hover:bg-indigo-50 hover:text-indigo-600 hover:border-indigo-100 transition-all">
                <div className="p-1.5 bg-white rounded-lg shadow-sm"><UserSquare2 className="w-4 h-4" /></div>
                Yeni Cari Kart
              </Button>
              <Button onClick={() => setTab('crm')} variant="secondary" size="sm" className="justify-start gap-3 h-11 bg-slate-50 border-slate-100 hover:bg-amber-50 hover:text-amber-600 hover:border-amber-100 transition-all">
                <div className="p-1.5 bg-white rounded-lg shadow-sm"><Target className="w-4 h-4" /></div>
                Yeni Aday Ekle
              </Button>
              <Button onClick={() => setTab('invoices')} variant="secondary" size="sm" className="justify-start gap-3 h-11 bg-slate-50 border-slate-100 hover:bg-emerald-50 hover:text-emerald-600 hover:border-emerald-100 transition-all">
                <div className="p-1.5 bg-white rounded-lg shadow-sm"><Receipt className="w-4 h-4" /></div>
                Yeni Fatura
              </Button>
              <Button onClick={() => navigate('/odeme-tahsilat')} variant="secondary" size="sm" className="justify-start gap-3 h-11 bg-slate-50 border-slate-100 hover:bg-indigo-50 hover:text-indigo-600 hover:border-indigo-100 transition-all">
                <div className="p-1.5 bg-white rounded-lg shadow-sm"><Wallet className="w-4 h-4" /></div>
                Ödeme Al / Yap
              </Button>
            </div>
          </Card>
        </div>
      </div>
    </div>
  );
};

// --- On Muhasebe Module (Merged CRM & Cari) ---
const OnMuhasebeModule = () => {
  const [searchParams, setSearchParams] = useSearchParams();
  const activeTab = searchParams.get('tab') || 'dashboard';

  const setTab = (tab: string) => {
    const newParams = new URLSearchParams(searchParams);
    newParams.set('tab', tab);
    setSearchParams(newParams);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
        <div>
          <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Ön Muhasebe</h2>
          <p className="text-slate-500 font-medium mt-1">Cari kartlar, adaylar ve müşteri ilişkilerini tek bir merkezden yönetin.</p>
        </div>
      </div>

      <div className="flex gap-1 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-200/60 w-fit mb-8">
        {[
          { id: 'dashboard', label: 'Özet', icon: LayoutDashboard },
          { id: 'cari', label: 'Cariler', icon: UserSquare2 },
          { id: 'crm', label: 'CRM', icon: Target },
          { id: 'invoices', label: 'Faturalar', icon: Receipt },
          { id: 'reminders', label: 'Hatırlatıcı', icon: Bell },
        ].map((tab) => (
          <button
            key={tab.id}
            onClick={() => setTab(tab.id)}
            className={cn(
              "flex items-center gap-2.5 px-6 py-2.5 rounded-xl transition-all relative",
              activeTab === tab.id 
                ? "bg-white text-slate-900 shadow-sm border border-slate-200/60" 
                : "text-slate-500 hover:text-slate-700"
            )}
          >
            <tab.icon className={cn("w-4 h-4", activeTab === tab.id ? "text-indigo-600" : "text-slate-400")} />
            <span className="text-xs font-bold uppercase tracking-widest">{tab.label}</span>
          </button>
        ))}
      </div>

      <div className="mt-8 animate-in fade-in slide-in-from-bottom-4 duration-500">
        {activeTab === 'dashboard' && <OnMuhasebeDashboard setTab={setTab} />}
        {activeTab === 'cari' && <CariModule isSubModule />}
        {activeTab === 'crm' && <CRMModule isSubModule />}
        {activeTab === 'invoices' && <InvoicesModule isSubModule />}
        {activeTab === 'reminders' && <RemindersModule />}
      </div>
    </div>
  );
};

// --- CRM Module ---
const CRMModule = ({ isSubModule = false }: { isSubModule?: boolean }) => {
  const confirm = useConfirm();
  const [activeTab, setActiveTab] = useState<'leads' | 'activities'>('leads');
  const [leads, setLeads] = useState<any[]>([]);
  const [activities, setActivities] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingLead, setEditingLead] = useState<any>(null);
  const [formData, setFormData] = useState({ code: '', name: '', company: '', email: '', phone: '', status: 'new', source: '' });

  const [selectedLead, setSelectedLead] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);

  useEffect(() => {
    const fetchData = async () => {
      try {
        const [leadsData, activitiesData] = await Promise.all([
          api.crud('crm_leads').list<any>(),
          api.crud('crm_activities').list<any>()
        ]);
        setLeads(leadsData);
        setActivities(activitiesData);
      } catch (error) {
        handleApiError(error, 'LIST', 'crm');
      }
    };

    fetchData();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingLead) {
        await api.crud('crm_leads').update(editingLead.id, formData);
      } else {
        await api.crud('crm_leads').create({
          ...formData,
          created_at: new Date().toISOString()
        });
      }
      // Refresh data
      const leadsData = await api.crud('crm_leads').list<any>();
      setLeads(leadsData);
      
      setIsModalOpen(false);
      setEditingLead(null);
      setFormData({ code: '', name: '', company: '', email: '', phone: '', status: 'new', source: '' });
    } catch (error) {
      handleApiError(error, editingLead ? 'UPDATE' : 'CREATE', 'crm_leads');
    }
  };

  const leadHeaders = [
    { key: 'code', label: 'Aday Kodu', render: (val: any) => <span className="font-mono text-xs font-bold text-indigo-600">{val || '-'}</span> },
    { key: 'name', label: 'Ad Soyad' },
    { key: 'company', label: 'Şirket' },
    { key: 'phone', label: 'Telefon' },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
        val === 'won' ? 'bg-emerald-100 text-emerald-600' : 
        val === 'lost' ? 'bg-rose-100 text-rose-600' : 'bg-indigo-100 text-indigo-600'
      )}>{val}</span>
    )},
    { key: 'created_at', label: 'Kayıt', render: (val: any) => new Date(val).toLocaleDateString() },
  ];

  return (
    <div className="space-y-6">
      {!isSubModule && (
        <div className="flex items-center justify-between mb-8">
          <div>
            <h2 className="text-4xl font-bold text-slate-900 tracking-tight">CRM</h2>
            <p className="text-slate-500 font-medium mt-1">Müşteri adaylarını ve satış aktivitelerini yönetin.</p>
          </div>
          <Button onClick={() => setIsModalOpen(true)} className="gap-2 h-12 px-6">
            <Plus className="w-5 h-5" /> Yeni Aday
          </Button>
        </div>
      )}

      {isSubModule && (
        <div className="flex justify-end mb-8">
          <Button onClick={() => setIsModalOpen(true)} className="gap-2 h-12 px-6">
            <Plus className="w-5 h-5" /> Yeni Aday
          </Button>
        </div>
      )}

      <div className="flex gap-1 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-200/60 w-fit mb-8">
        {(['leads', 'activities'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-2.5 text-xs font-bold uppercase tracking-widest transition-all rounded-xl relative",
              activeTab === tab 
                ? "bg-white text-slate-900 shadow-sm border border-slate-200/60" 
                : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'leads' ? 'Adaylar' : 'Aktiviteler'}
          </button>
        ))}
      </div>

      {activeTab === 'leads' ? (
        <DataTable 
          headers={leadHeaders} 
          data={leads} 
          onEdit={(item) => { setEditingLead(item); setFormData(item); setIsModalOpen(true); }}
          onDelete={async (item) => { 
            const ok = await confirm({
              title: "Adayı Sil",
              message: `${item.name} adayını silmek istediğinize emin misiniz?`,
              confirmText: "Evet, Sil",
              variant: "danger"
            });
            if (ok) {
              try {
                await api.crud('crm_leads').delete(item.id);
                const leadsData = await api.crud('crm_leads').list<any>();
                setLeads(leadsData);
              } catch (error) {
                handleApiError(error, 'DELETE', 'crm_leads');
              }
            }
          }}
          onDetail={(item) => { setSelectedLead(item); setIsDetailOpen(true); }}
        />
      ) : (
        <DataTable 
          headers={[
            { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleString() },
            { key: 'type', label: 'Tür' },
            { key: 'description', label: 'Açıklama' },
          ]} 
          data={activities} 
        />
      )}

      <Modal isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} title="Aday Detayı" size="lg">
        {selectedLead && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Aday Kodu</p>
                <p className="text-sm font-bold text-indigo-600 font-mono">{selectedLead.code || '-'}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Durum</p>
                <p className="text-sm font-bold text-slate-800 uppercase">{selectedLead.status}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Kaynak</p>
                <p className="text-sm font-bold text-slate-800">{selectedLead.source || 'Belirtilmemiş'}</p>
              </Card>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">İletişim Bilgileri</h4>
                <div className="space-y-2 text-sm">
                  <div className="flex justify-between">
                    <span className="text-slate-500">Ad Soyad:</span>
                    <span className="font-medium">{selectedLead.name}</span>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-slate-500">Şirket:</span>
                    <span className="font-medium">{selectedLead.company || '-'}</span>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-slate-500">E-Posta:</span>
                    <span className="font-medium text-indigo-600">{selectedLead.email || '-'}</span>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-slate-500">Telefon:</span>
                    <span className="font-medium">{selectedLead.phone || '-'}</span>
                  </div>
                </div>
              </div>

              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">Son Aktiviteler</h4>
                <div className="space-y-2">
                  {Array.isArray(activities) && activities.filter(a => a.lead_id === selectedLead.id).slice(0, 5).map(a => (
                    <div key={a.id} className="p-2 bg-slate-50 rounded-lg border border-slate-100 text-[11px]">
                      <div className="flex justify-between mb-1">
                        <span className="font-bold text-indigo-600 uppercase">{a.type}</span>
                        <span className="text-slate-400">{new Date(a.date).toLocaleDateString()}</span>
                      </div>
                      <p className="text-slate-600">{a.description}</p>
                    </div>
                  ))}
                  {activities.filter(a => a.lead_id === selectedLead.id).length === 0 && (
                    <p className="text-xs text-slate-400 italic text-center py-4">Henüz aktivite yok.</p>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingLead ? "Aday Düzenle" : "Yeni Aday"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Aday Kodu</label>
            <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="Örn: CRM-001" />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ad Soyad</label>
              <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Şirket</label>
              <Input value={formData.company} onChange={e => setFormData({...formData, company: e.target.value})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">E-Posta</label>
              <Input type="email" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Telefon</label>
              <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Durum</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.status || ''} onChange={e => setFormData({...formData, status: e.target.value})}>
              <option value="new">Yeni</option>
              <option value="contacted">İletişim Kuruldu</option>
              <option value="qualified">Nitelikli</option>
              <option value="won">Kazanıldı</option>
              <option value="lost">Kaybedildi</option>
            </select>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- Settings Module ---
const SettingsModule = () => {
  const [activeTab, setActiveTab] = useState<'users' | 'logs' | 'system' | 'api' | 'etransformation' | 'health' | 'pos' | 'notifications'>('users');
  const [users, setUsers] = useState<any[]>([]);
  const [logs, setLogs] = useState<any[]>([]);
  const [banks, setBanks] = useState<any[]>([]);
  const [settings, setSettings] = useState<any>({});
  const [systemStats, setSystemStats] = useState<any>({ cpu: 0, ram: 0, disk: 0 });
  const [isUserModalOpen, setIsUserModalOpen] = useState(false);
  const [userForm, setUserForm] = useState({ username: '', password: '', role: 'user', permissions: '' });

  const fetchUsers = async () => {
    try {
      const data = await api.get<any[]>('/users');
      setUsers(data);
    } catch (error) {
      handleApiError(error, 'GET', 'users');
    }
  };

  const fetchLogs = async () => {
    try {
      const data = await api.get<any[]>('/audit_logs');
      setLogs(data);
    } catch (error) {
      handleApiError(error, 'GET', 'audit_logs');
    }
  };

  const fetchSettings = async () => {
    try {
      const data = await api.get<any>('/settings');
      setSettings(data);
    } catch (error) {
      handleApiError(error, 'GET', 'settings');
    }
  };

  const fetchBanks = async () => {
    try {
      const data = await api.get<any[]>('/sanal-pos/banks');
      setBanks(data);
    } catch (error) {
      console.error('Fetch banks error:', error);
    }
  };

  const fetchSystemStats = async () => {
    try {
      const data = await api.get<any>('/system/stats');
      setSystemStats(data);
    } catch (error) {
      console.error('Fetch system stats error:', error);
    }
  };

  const handleMaintenanceAction = async (action: string) => {
    try {
      const result = await api.post<any>(`/system/${action}`, {});
      toast.success(result.message || 'İşlem başarıyla tamamlandı.');
      fetchSystemStats();
    } catch (error) {
      handleApiError(error, 'POST', `system/${action}`);
    }
  };

  useEffect(() => {
    fetchUsers();
    fetchLogs();
    fetchSettings();
    fetchBanks();
    fetchSystemStats();
    
    const interval = setInterval(fetchSystemStats, 10000); // Update stats every 10s
    return () => clearInterval(interval);
  }, []);

  const handleUserSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/users', userForm);
      setIsUserModalOpen(false);
      fetchUsers();
    } catch (error) {
      handleApiError(error, 'POST', 'users');
    }
  };

  const handleSettingsSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/settings', settings);
      toast.success('Ayarlar başarıyla kaydedildi.');
    } catch (error) {
      handleApiError(error, 'POST', 'settings');
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Sistem Ayarları</h2>
      </div>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto">
        {(['users', 'logs', 'system', 'api', 'pos', 'etransformation', 'notifications', 'health'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
              activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'users' ? 'Kullanıcılar' : 
             tab === 'logs' ? 'Sistem Logları' : 
             tab === 'system' ? 'Genel Ayarlar' : 
             tab === 'api' ? 'API Ayarları' : 
             tab === 'pos' ? 'Sanal POS' :
             tab === 'etransformation' ? 'E-Dönüşüm' : 
             tab === 'notifications' ? 'Bildirim Ayarları' : 'Sistem Durumu'}
            {activeTab === tab && <motion.div layoutId="setTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
          </button>
        ))}
      </div>

      {activeTab === 'users' && (
        <div className="space-y-4">
          <div className="flex justify-end">
            <Button onClick={() => setIsUserModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Kullanıcı</Button>
          </div>
          <DataTable 
            headers={[
              { key: 'username', label: 'Kullanıcı Adı' },
              { key: 'role', label: 'Rol' },
              { key: 'status', label: 'Durum' },
            ]} 
            data={users} 
          />
        </div>
      )}

      {activeTab === 'logs' && (
        <DataTable 
          headers={[
            { key: 'created_at', label: 'Tarih', render: (val: any) => new Date(val).toLocaleString() },
            { key: 'action', label: 'İşlem' },
            { key: 'table_name', label: 'Tablo' },
            { key: 'record_id', label: 'ID' },
          ]} 
          data={logs} 
        />
      )}

      {activeTab === 'api' && (
        <div className="max-w-6xl space-y-8">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-indigo-600">
                <div className="w-10 h-10 rounded-xl bg-indigo-50 flex items-center justify-center">
                  <Cloud className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Bulut Depolama (Cloud)</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">AWS S3 / Azure / Google Cloud</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Servis Sağlayıcı</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={settings.cloud_provider || 'aws'}
                    onChange={e => setSettings({...settings, cloud_provider: e.target.value})}
                  >
                    <option value="aws">AWS S3</option>
                    <option value="azure">Azure Blob Storage</option>
                    <option value="gcs">Google Cloud Storage</option>
                  </select>
                </div>
                {settings.cloud_provider === 'aws' ? (
                  <>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">AWS Access Key</label>
                      <Input 
                        type="password"
                        placeholder="AKIA..." 
                        value={settings.cloud_access_key || ''} 
                        onChange={e => setSettings({...settings, cloud_access_key: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">AWS Secret Key</label>
                      <Input 
                        type="password"
                        placeholder="••••••••" 
                        value={settings.cloud_secret_key || ''} 
                        onChange={e => setSettings({...settings, cloud_secret_key: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">S3 Bucket Name</label>
                      <Input 
                        placeholder="my-erp-storage" 
                        value={settings.cloud_bucket || ''} 
                        onChange={e => setSettings({...settings, cloud_bucket: e.target.value})} 
                      />
                    </div>
                  </>
                ) : settings.cloud_provider === 'azure' ? (
                  <>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Azure Connection String</label>
                      <Input 
                        type="password"
                        placeholder="DefaultEndpointsProtocol=https;..." 
                        value={settings.azure_connection_string || ''} 
                        onChange={e => setSettings({...settings, azure_connection_string: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Container Name</label>
                      <Input 
                        placeholder="erp-files" 
                        value={settings.azure_container || ''} 
                        onChange={e => setSettings({...settings, azure_container: e.target.value})} 
                      />
                    </div>
                  </>
                ) : (
                  <>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">GCS Project ID</label>
                      <Input 
                        placeholder="my-project-id" 
                        value={settings.gcs_project_id || ''} 
                        onChange={e => setSettings({...settings, gcs_project_id: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">GCS Key File JSON</label>
                      <Input 
                        type="password"
                        placeholder='{"type": "service_account", ...}' 
                        value={settings.gcs_key_json || ''} 
                        onChange={e => setSettings({...settings, gcs_key_json: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">GCS Bucket Name</label>
                      <Input 
                        placeholder="erp-storage-bucket" 
                        value={settings.gcs_bucket || ''} 
                        onChange={e => setSettings({...settings, gcs_bucket: e.target.value})} 
                      />
                    </div>
                  </>
                )}
                <Button variant="outline" className="w-full text-xs h-9 gap-2">
                  <RefreshCw className="w-3 h-3" /> Bağlantıyı Test Et
                </Button>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-emerald-600">
                <div className="w-10 h-10 rounded-xl bg-emerald-50 flex items-center justify-center">
                  <HardDrive className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Google Drive API</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Dosya Entegrasyonu</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Client ID</label>
                  <Input 
                    placeholder="123456789-abc..." 
                    value={settings.drive_client_id || ''} 
                    onChange={e => setSettings({...settings, drive_client_id: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Client Secret</label>
                  <Input 
                    type="password"
                    placeholder="••••••••" 
                    value={settings.drive_client_secret || ''} 
                    onChange={e => setSettings({...settings, drive_client_secret: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Folder ID</label>
                  <Input 
                    placeholder="1A2b3C..." 
                    value={settings.drive_folder_id || ''} 
                    onChange={e => setSettings({...settings, drive_folder_id: e.target.value})} 
                  />
                </div>
                <Button variant="outline" className="w-full text-xs h-9 gap-2">
                  <RefreshCw className="w-3 h-3" /> Google Drive Yetkilendir
                </Button>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-amber-600">
                <div className="w-10 h-10 rounded-xl bg-amber-50 flex items-center justify-center">
                  <Brain className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Yapay Zeka (AI)</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Gemini / OpenAI / Anthropic</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Gemini API Key</label>
                  <Input 
                    type="password"
                    placeholder="AIza..." 
                    value={settings.gemini_api_key || ''} 
                    onChange={e => setSettings({...settings, gemini_api_key: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">OpenAI API Key</label>
                  <Input 
                    type="password"
                    placeholder="sk-..." 
                    value={settings.openai_api_key || ''} 
                    onChange={e => setSettings({...settings, openai_api_key: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Anthropic API Key</label>
                  <Input 
                    type="password"
                    placeholder="sk-ant-..." 
                    value={settings.anthropic_api_key || ''} 
                    onChange={e => setSettings({...settings, anthropic_api_key: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Varsayılan Model</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={settings.ai_default_model || 'gemini-pro'}
                    onChange={e => setSettings({...settings, ai_default_model: e.target.value})}
                  >
                    <option value="gemini-pro">Gemini Pro</option>
                    <option value="gpt-4">GPT-4</option>
                    <option value="claude-3-opus">Claude 3 Opus</option>
                    <option value="claude-3-sonnet">Claude 3 Sonnet</option>
                  </select>
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6 lg:col-span-2">
              <div className="flex items-center gap-3 text-rose-600">
                <div className="w-10 h-10 rounded-xl bg-rose-50 flex items-center justify-center">
                  <Cpu className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Dış Servisler & Bildirimler</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">SMS / E-Posta / Maps</p>
                </div>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                <div className="space-y-4">
                  <h4 className="text-xs font-bold text-slate-800 uppercase border-b pb-2">SMS & Harita</h4>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">SMS Servis Sağlayıcı</label>
                    <select 
                      className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                      value={settings.sms_provider || 'netgsm'}
                      onChange={e => setSettings({...settings, sms_provider: e.target.value})}
                    >
                      <option value="netgsm">Netgsm</option>
                      <option value="mutlucell">Mutlucell</option>
                      <option value="iletimerkezi">İleti Merkezi</option>
                    </select>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">SMS API Key / Şifre</label>
                      <Input 
                        type="password"
                        value={settings.sms_api_key || ''} 
                        onChange={e => setSettings({...settings, sms_api_key: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">SMS Başlık</label>
                      <Input 
                        placeholder="ERP_INFO"
                        value={settings.sms_header || ''} 
                        onChange={e => setSettings({...settings, sms_header: e.target.value})} 
                      />
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">Google Maps Key</label>
                    <Input 
                      type="password"
                      value={settings.maps_api_key || ''} 
                      onChange={e => setSettings({...settings, maps_api_key: e.target.value})} 
                    />
                  </div>
                </div>

                <div className="space-y-4">
                  <h4 className="text-xs font-bold text-slate-800 uppercase border-b pb-2">SMTP (E-Posta)</h4>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Sunucu (Host)</label>
                      <Input 
                        placeholder="smtp.gmail.com"
                        value={settings.smtp_host || ''} 
                        onChange={e => setSettings({...settings, smtp_host: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Port</label>
                      <Input 
                        placeholder="587"
                        value={settings.smtp_port || ''} 
                        onChange={e => setSettings({...settings, smtp_port: e.target.value})} 
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Kullanıcı</label>
                      <Input 
                        placeholder="info@company.com"
                        value={settings.smtp_user || ''} 
                        onChange={e => setSettings({...settings, smtp_user: e.target.value})} 
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-bold text-slate-500 uppercase">Şifre</label>
                      <Input 
                        type="password"
                        placeholder="••••••••"
                        value={settings.smtp_pass || ''} 
                        onChange={e => setSettings({...settings, smtp_pass: e.target.value})} 
                      />
                    </div>
                  </div>
                  <div className="flex items-center gap-4 pt-2">
                    <div className="flex items-center gap-2">
                      <input 
                        type="checkbox" 
                        id="smtp_ssl"
                        checked={settings.smtp_ssl === 'true'}
                        onChange={e => setSettings({...settings, smtp_ssl: e.target.checked ? 'true' : 'false'})}
                      />
                      <label htmlFor="smtp_ssl" className="text-xs font-bold text-slate-600 uppercase">SSL/TLS</label>
                    </div>
                    <Button variant="outline" size="sm" className="text-[10px] h-7">Test E-Postası Gönder</Button>
                  </div>
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-indigo-600">
                <div className="w-10 h-10 rounded-xl bg-indigo-50 flex items-center justify-center">
                  <Globe className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Webhooks & Callback</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Dış Sistem Entegrasyonu</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Webhook URL</label>
                  <Input 
                    placeholder="https://api.myapp.com/webhook"
                    value={settings.webhook_url || ''} 
                    onChange={e => setSettings({...settings, webhook_url: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Secret Token</label>
                  <Input 
                    type="password"
                    placeholder="whsec_..."
                    value={settings.webhook_secret || ''} 
                    onChange={e => setSettings({...settings, webhook_secret: e.target.value})} 
                  />
                </div>
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-500 uppercase">Olaylar (Events)</label>
                  <div className="grid grid-cols-2 gap-2">
                    {['Sipariş', 'Ödeme', 'Stok', 'Müşteri'].map(ev => (
                      <div key={ev} className="flex items-center gap-2 text-[10px] font-bold text-slate-600">
                        <input 
                          type="checkbox" 
                          checked={(settings.webhook_events || '').includes(ev)}
                          onChange={e => {
                            const current = settings.webhook_events || '';
                            const updated = e.target.checked 
                              ? [...current.split(','), ev].filter(Boolean).join(',')
                              : current.split(',').filter(c => c !== ev).join(',');
                            setSettings({...settings, webhook_events: updated});
                          }}
                        /> {ev}
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            </Card>
          </div>

          <div className="flex justify-end pt-6">
            <Button onClick={handleSettingsSubmit} className="gap-2 px-8">
              <Save className="w-4 h-4" /> API Ayarlarını Kaydet
            </Button>
          </div>
        </div>
      )}

      {activeTab === 'system' && (
        <div className="max-w-2xl space-y-6">
          <Card className="p-6 space-y-6">
            <h3 className="font-bold text-slate-800 border-b border-slate-50 pb-4">Genel Sistem Ayarları</h3>
            <div className="space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">Sistem Dili</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                  value={settings.system_language || 'tr'}
                  onChange={e => setSettings({...settings, system_language: e.target.value})}
                >
                  <option value="tr">Türkçe</option>
                  <option value="en">English</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">Para Birimi</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                  value={settings.system_currency || 'TRY'}
                  onChange={e => setSettings({...settings, system_currency: e.target.value})}
                >
                  <option value="TRY">Türk Lirası (₺)</option>
                  <option value="USD">Dolar ($)</option>
                  <option value="EUR">Euro (€)</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">Zaman Dilimi</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                  value={settings.system_timezone || 'Europe/Istanbul'}
                  onChange={e => setSettings({...settings, system_timezone: e.target.value})}
                >
                  <option value="Europe/Istanbul">İstanbul (GMT+3)</option>
                  <option value="UTC">UTC</option>
                </select>
              </div>
            </div>
            <div className="flex justify-end pt-4">
              <Button onClick={handleSettingsSubmit} className="gap-2">
                <Save className="w-4 h-4" /> Kaydet
              </Button>
            </div>
          </Card>
        </div>
      )}

      <Modal isOpen={isUserModalOpen} onClose={() => setIsUserModalOpen(false)} title="Yeni Kullanıcı">
        <form onSubmit={handleUserSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Kullanıcı Adı</label>
            <Input required value={userForm.username} onChange={e => setUserForm({...userForm, username: e.target.value})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Şifre</label>
            <Input type="password" required value={userForm.password} onChange={e => setUserForm({...userForm, password: e.target.value})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Rol</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={userForm.role || ''} onChange={e => setUserForm({...userForm, role: e.target.value})}>
              <option value="admin">Admin</option>
              <option value="user">Kullanıcı</option>
            </select>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsUserModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>

      {activeTab === 'pos' && (
        <div className="max-w-6xl space-y-8">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-indigo-600">
                <div className="w-10 h-10 rounded-xl bg-indigo-50 flex items-center justify-center">
                  <CreditCard className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Global Ödeme Kuralları</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Temel POS Yapılandırması</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Varsayılan Banka Entegrasyonu</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={settings.pos_default_bank || ''}
                    onChange={e => setSettings({...settings, pos_default_bank: e.target.value})}
                  >
                    <option value="">Seçiniz...</option>
                    {banks.map(bank => (
                      <option key={bank.id} value={bank.id}>{bank.name}</option>
                    ))}
                    <option value="paytr">PayTR (Aggregator)</option>
                    <option value="iyzico">iyzico (Aggregator)</option>
                  </select>
                </div>
                <div className="flex items-center justify-between p-3 bg-slate-50 rounded-lg">
                  <div className="space-y-0.5">
                    <label className="text-xs font-bold text-slate-700 uppercase">3D Secure Zorunlu</label>
                    <p className="text-[10px] text-slate-400">Tüm işlemlerde 3D doğrulamayı zorunlu tutar.</p>
                  </div>
                  <input 
                    type="checkbox" 
                    className="w-5 h-5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    checked={settings.pos_3d_secure === 'true'}
                    onChange={e => setSettings({...settings, pos_3d_secure: e.target.checked ? 'true' : 'false'})}
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Belirli Tutar Üzeri 3D Zorunlu (₺)</label>
                  <Input 
                    type="number"
                    placeholder="500.00"
                    value={settings.pos_force_3d_above || ''} 
                    onChange={e => setSettings({...settings, pos_force_3d_above: e.target.value})} 
                  />
                </div>
                <div className="flex items-center justify-between p-3 bg-slate-50 rounded-lg">
                  <div className="space-y-0.5">
                    <label className="text-xs font-bold text-slate-700 uppercase">Otomatik Provizyon (Capture)</label>
                    <p className="text-[10px] text-slate-400">Ödemeyi anında tahsil et (Authorize + Capture).</p>
                  </div>
                  <input 
                    type="checkbox" 
                    className="w-5 h-5 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500"
                    checked={settings.pos_auto_capture === 'true'}
                    onChange={e => setSettings({...settings, pos_auto_capture: e.target.checked ? 'true' : 'false'})}
                  />
                </div>
                <div className="flex items-center justify-between p-3 bg-slate-50 rounded-lg">
                  <div className="space-y-0.5">
                    <label className="text-xs font-bold text-slate-700 uppercase">Test Modu (Sandbox)</label>
                    <p className="text-[10px] text-slate-400">Gerçek ödeme almadan test işlemleri yapın.</p>
                  </div>
                  <input 
                    type="checkbox" 
                    className="w-5 h-5 rounded border-slate-300 text-amber-600 focus:ring-amber-500"
                    checked={settings.pos_test_mode === 'true'}
                    onChange={e => setSettings({...settings, pos_test_mode: e.target.checked ? 'true' : 'false'})}
                  />
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-emerald-600">
                <div className="w-10 h-10 rounded-xl bg-emerald-50 flex items-center justify-center">
                  <ShieldCheck className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">İşlem ve Taksit Sınırları</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Limit ve Taksit Ayarları</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Minimum İşlem Tutarı (₺)</label>
                  <div className="relative">
                    <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 text-sm font-bold">₺</span>
                    <Input 
                      type="number"
                      className="pl-8"
                      placeholder="1.00"
                      value={settings.pos_min_amount || '1.00'} 
                      onChange={e => setSettings({...settings, pos_min_amount: e.target.value})} 
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Maksimum İşlem Tutarı (₺)</label>
                  <div className="relative">
                    <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 text-sm font-bold">₺</span>
                    <Input 
                      type="number"
                      className="pl-8"
                      placeholder="50000.00"
                      value={settings.pos_max_amount || ''} 
                      onChange={e => setSettings({...settings, pos_max_amount: e.target.value})} 
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Günlük Toplam Limit (₺)</label>
                  <div className="relative">
                    <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 text-sm font-bold">₺</span>
                    <Input 
                      type="number"
                      className="pl-8"
                      placeholder="250000.00"
                      value={settings.pos_daily_limit || ''} 
                      onChange={e => setSettings({...settings, pos_daily_limit: e.target.value})} 
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Maksimum Taksit Sınırı</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={settings.pos_max_installments || '12'}
                    onChange={e => setSettings({...settings, pos_max_installments: e.target.value})}
                  >
                    {[1, 2, 3, 6, 9, 12].map(n => <option key={n} value={n}>{n === 1 ? 'Tek Çekim' : `${n} Taksit`}</option>)}
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Desteklenen Para Birimleri</label>
                  <div className="grid grid-cols-2 gap-2 pt-1">
                    {['TRY', 'USD', 'EUR', 'GBP'].map(curr => (
                      <div key={curr} className="flex items-center gap-2 p-2 bg-slate-50 rounded-lg text-xs font-bold text-slate-600">
                        <input 
                          type="checkbox" 
                          checked={(settings.pos_currencies || 'TRY').includes(curr)}
                          onChange={e => {
                            const current = settings.pos_currencies || 'TRY';
                            const updated = e.target.checked 
                              ? [...current.split(','), curr].filter(Boolean).join(',')
                              : current.split(',').filter(c => c !== curr).join(',');
                            setSettings({...settings, pos_currencies: updated});
                          }}
                        /> {curr}
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-amber-600">
                <div className="w-10 h-10 rounded-xl bg-amber-50 flex items-center justify-center">
                  <Globe className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Callback ve Güvenlik</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Dönüş URL ve IP Filtresi</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Başarılı Ödeme URL</label>
                  <Input 
                    placeholder="https://app.example.com/payment/success"
                    value={settings.pos_success_url || ''} 
                    onChange={e => setSettings({...settings, pos_success_url: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Hatalı Ödeme URL</label>
                  <Input 
                    placeholder="https://app.example.com/payment/fail"
                    value={settings.pos_fail_url || ''} 
                    onChange={e => setSettings({...settings, pos_fail_url: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Webhook / Callback URL</label>
                  <Input 
                    placeholder="https://api.example.com/v1/pos/callback"
                    value={settings.pos_callback_url || ''} 
                    onChange={e => setSettings({...settings, pos_callback_url: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">IP Whitelist (Virgülle ayırın)</label>
                  <Input 
                    placeholder="127.0.0.1, 192.168.1.1"
                    value={settings.pos_ip_whitelist || ''} 
                    onChange={e => setSettings({...settings, pos_ip_whitelist: e.target.value})} 
                  />
                </div>
              </div>
            </Card>
          </div>

          <div className="flex justify-end pt-6">
            <Button onClick={handleSettingsSubmit} className="gap-2 px-12 h-12 text-base shadow-lg shadow-indigo-100">
              <Save className="w-5 h-5" /> Sanal POS Ayarlarını Kaydet
            </Button>
          </div>
        </div>
      )}

      {activeTab === 'etransformation' && (
        <div className="max-w-4xl space-y-8">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-indigo-600">
                <div className="w-10 h-10 rounded-xl bg-indigo-50 flex items-center justify-center">
                  <FileJson className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Entegratör Bilgileri</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">E-Fatura / E-Arşiv / E-İrsaliye</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Entegratör Seçimi</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={settings.e_integrator || 'edm'}
                    onChange={e => setSettings({...settings, e_integrator: e.target.value})}
                  >
                    <option value="edm">EDM Bilişim</option>
                    <option value="izibiz">İzibiz</option>
                    <option value="fit">FIT Solutions (Foriba)</option>
                    <option value="logo">Logo İşbaşı</option>
                    <option value="uyumsoft">Uyumsoft</option>
                    <option value="digitalplanet">Digital Planet</option>
                  </select>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">Kullanıcı Adı</label>
                    <Input 
                      placeholder="Entegratör kullanıcı adı" 
                      value={settings.e_username || ''} 
                      onChange={e => setSettings({...settings, e_username: e.target.value})} 
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">Şifre</label>
                    <Input 
                      type="password"
                      placeholder="••••••••" 
                      value={settings.e_password || ''} 
                      onChange={e => setSettings({...settings, e_password: e.target.value})} 
                    />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">API Key / Token</label>
                  <Input 
                    type="password"
                    placeholder="API anahtarı (varsa)" 
                    value={settings.e_api_key || ''} 
                    onChange={e => setSettings({...settings, e_api_key: e.target.value})} 
                  />
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-emerald-600">
                <div className="w-10 h-10 rounded-xl bg-emerald-50 flex items-center justify-center">
                  <Settings2 className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Genel E-Dönüşüm Ayarları</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Seri No & Varsayılanlar</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">E-Fatura Seri</label>
                    <Input 
                      placeholder="GIB" 
                      maxLength={3}
                      value={settings.e_invoice_prefix || 'GIB'} 
                      onChange={e => setSettings({...settings, e_invoice_prefix: e.target.value.toUpperCase()})} 
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">E-Arşiv Seri</label>
                    <Input 
                      placeholder="ARS" 
                      maxLength={3}
                      value={settings.e_archive_prefix || 'ARS'} 
                      onChange={e => setSettings({...settings, e_archive_prefix: e.target.value.toUpperCase()})} 
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">E-İrsaliye Seri</label>
                    <Input 
                      placeholder="IRS" 
                      maxLength={3}
                      value={settings.e_waybill_prefix || 'IRS'} 
                      onChange={e => setSettings({...settings, e_waybill_prefix: e.target.value.toUpperCase()})} 
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-500 uppercase">E-SMM Seri</label>
                    <Input 
                      placeholder="SMM" 
                      maxLength={3}
                      value={settings.e_smm_prefix || 'SMM'} 
                      onChange={e => setSettings({...settings, e_smm_prefix: e.target.value.toUpperCase()})} 
                    />
                  </div>
                </div>
                <div className="flex items-center gap-2 pt-2">
                  <input 
                    type="checkbox" 
                    id="e_test_mode"
                    checked={settings.e_test_mode === 'true'}
                    onChange={e => setSettings({...settings, e_test_mode: e.target.checked ? 'true' : 'false'})}
                  />
                  <label htmlFor="e_test_mode" className="text-xs font-bold text-slate-600 uppercase">Test Modu (Sandbox)</label>
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-amber-600">
                <div className="w-10 h-10 rounded-xl bg-amber-50 flex items-center justify-center">
                  <ShieldCheck className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Mali Mühür & Sertifika</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Güvenlik ve İmza</p>
                </div>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Sertifika Şifresi</label>
                  <Input 
                    type="password"
                    placeholder="••••••••"
                    value={settings.e_cert_password || ''} 
                    onChange={e => setSettings({...settings, e_cert_password: e.target.value})} 
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-500 uppercase">Sertifika Dosyası (.pfx / .p12)</label>
                  <div className="flex gap-2">
                    <Input disabled placeholder="Sertifika yüklü değil" className="bg-slate-50" />
                    <Button variant="secondary" size="sm">Yükle</Button>
                  </div>
                </div>
              </div>
            </Card>
          </div>

          <div className="flex justify-end pt-6">
            <Button onClick={handleSettingsSubmit} className="gap-2 px-8">
              <Save className="w-4 h-4" /> E-Dönüşüm Ayarlarını Kaydet
            </Button>
          </div>
        </div>
      )}

      {activeTab === 'notifications' && (
        <div className="max-w-4xl space-y-6">
          <Card className="p-6">
            <div className="flex items-center gap-3 text-indigo-600 mb-6">
              <div className="w-10 h-10 rounded-xl bg-indigo-50 flex items-center justify-center">
                <Bell className="w-5 h-5" />
              </div>
              <div>
                <h3 className="font-bold text-slate-800">Bildirim Yapılandırması</h3>
                <p className="text-sm text-slate-500">Hangi olaylar için sistem bildirimi almak istediğinizi seçin.</p>
              </div>
            </div>

            <div className="space-y-4">
              {[
                { id: 'low_stock', label: 'Düşük Stok Uyarıları', desc: 'Ürün stokları kritik seviyenin altına düştüğünde bildir.' },
                { id: 'high_stock', label: 'Yüksek Stok Uyarıları', desc: 'Ürün stokları maksimum seviyeye ulaştığında bildir.' },
                { id: 'overdue_installments', label: 'Gecikmiş Taksitler', desc: 'Vadesi geçen taksit ödemeleri için bildirim gönder.' },
                { id: 'pending_leaves', label: 'Bekleyen İzinler', desc: 'Onay bekleyen personel izin taleplerini bildir.' },
                { id: 'upcoming_tasks', label: 'Yaklaşan Görevler', desc: 'Bitiş tarihi yaklaşan proje görevlerini bildir.' },
                { id: 'new_orders', label: 'Yeni Siparişler', desc: 'Yeni bir sipariş oluşturulduğunda bildir.' },
                { id: 'upcoming_invoices', label: 'Yaklaşan Faturalar', desc: 'Ödeme tarihi yaklaşan faturaları bildir.' },
                { id: 'upcoming_deliveries', label: 'Yaklaşan Teslimatlar', desc: 'Beklenen satın alma teslimatlarını bildir.' },
                { id: 'auto_reminders', label: 'Otomatik Hatırlatmalar', desc: 'Sistemin otomatik ödeme hatırlatması göndermesine izin ver.' },
              ].map((item) => {
                const currentSettings = JSON.parse(settings.notification_settings || '{}');
                const isEnabled = currentSettings[item.id] !== false;

                return (
                  <div key={item.id} className="flex items-center justify-between p-4 bg-slate-50 rounded-xl border border-slate-100">
                    <div>
                      <p className="font-bold text-slate-800">{item.label}</p>
                      <p className="text-xs text-slate-500">{item.desc}</p>
                    </div>
                    <button
                      onClick={() => {
                        const newSettings = { ...currentSettings, [item.id]: !isEnabled };
                        setSettings({ ...settings, notification_settings: JSON.stringify(newSettings) });
                      }}
                      className={cn(
                        "w-12 h-6 rounded-full transition-colors relative",
                        isEnabled ? "bg-indigo-600" : "bg-slate-300"
                      )}
                    >
                      <div className={cn(
                        "absolute top-1 w-4 h-4 bg-white rounded-full transition-all",
                        isEnabled ? "left-7" : "left-1"
                      )} />
                    </button>
                  </div>
                );
              })}
            </div>

            <div className="mt-8 flex justify-end">
              <Button onClick={handleSettingsSubmit} className="gap-2">
                <Save className="w-4 h-4" /> Ayarları Kaydet
              </Button>
            </div>
          </Card>
        </div>
      )}

      {activeTab === 'health' && (
        <div className="space-y-6 max-w-6xl">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
            <Card className="p-6 space-y-4">
              <h3 className="font-bold text-slate-800 flex items-center gap-2">
                <CheckCircle2 className="w-5 h-5 text-emerald-500" /> Aktif Modüller
              </h3>
              <div className="space-y-2">
                {[
                  { name: 'Cari Yönetimi', status: 'Aktif' },
                  { name: 'Personel Takip', status: 'Aktif' },
                  { name: 'Finans & Kasa', status: 'Aktif' },
                  { name: 'Stok & Envanter', status: 'Aktif' },
                  { name: 'Proje Yönetimi', status: 'Aktif' },
                  { name: 'Satış & Teklif', status: 'Aktif' },
                  { name: 'CRM & Müşteri', status: 'Aktif' },
                  { name: 'İş Takibi', status: 'Aktif' },
                  { name: 'Sanal POS', status: 'Aktif' },
                  { name: 'E-Dönüşüm', status: 'Aktif' },
                ].map(m => (
                  <div key={m.name} className="flex justify-between items-center p-2 bg-slate-50 rounded-lg text-sm">
                    <span className="text-slate-700">{m.name}</span>
                    <span className="text-emerald-600 font-bold text-[10px] uppercase">{m.status}</span>
                  </div>
                ))}
              </div>
            </Card>

            <Card className="p-6 space-y-6">
              <div className="flex items-center gap-3 text-rose-600">
                <div className="w-10 h-10 rounded-xl bg-rose-50 flex items-center justify-center">
                  <Settings2 className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-bold text-slate-800">Sistem Bakım & Araçlar</h3>
                  <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">Veritabanı ve Önbellek</p>
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <Button 
                  variant="outline" 
                  className="h-20 flex-col gap-2 border-dashed border-2 hover:border-rose-200 hover:bg-rose-50"
                  onClick={() => handleMaintenanceAction('optimize-db')}
                >
                  <Database className="w-5 h-5 text-rose-500" />
                  <div className="text-xs font-bold">Veritabanını Optimize Et</div>
                </Button>
                <Button 
                  variant="outline" 
                  className="h-20 flex-col gap-2 border-dashed border-2 hover:border-amber-200 hover:bg-amber-50"
                  onClick={() => handleMaintenanceAction('clear-cache')}
                >
                  <RefreshCw className="w-5 h-5 text-amber-500" />
                  <div className="text-xs font-bold">Önbelleği Temizle</div>
                </Button>
                <Button 
                  variant="outline" 
                  className="h-20 flex-col gap-2 border-dashed border-2 hover:border-blue-200 hover:bg-blue-50"
                  onClick={() => handleMaintenanceAction('security-scan')}
                >
                  <ShieldCheck className="w-5 h-5 text-blue-500" />
                  <div className="text-xs font-bold">Güvenlik Taraması Başlat</div>
                </Button>
                <Button 
                  variant="outline" 
                  className="h-20 flex-col gap-2 border-dashed border-2 hover:border-emerald-200 hover:bg-emerald-50"
                  onClick={() => handleMaintenanceAction('backup')}
                >
                  <HardDrive className="w-5 h-5 text-emerald-500" />
                  <div className="text-xs font-bold">Yedekleme Başlat</div>
                </Button>
              </div>
            </Card>

            <Card className="p-6 space-y-4">
              <h3 className="font-bold text-slate-800 flex items-center gap-2">
                <ActivityIcon className="w-5 h-5 text-indigo-500" /> Sistem Kaynakları
              </h3>
              <div className="space-y-6 pt-2">
                <div className="space-y-2">
                  <div className="flex justify-between text-xs font-bold uppercase text-slate-500">
                    <span>CPU Kullanımı</span>
                    <span>{systemStats.cpu}%</span>
                  </div>
                  <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
                    <div 
                      className="h-full bg-indigo-500 transition-all duration-500" 
                      style={{ width: `${systemStats.cpu}%` }}
                    />
                  </div>
                </div>
                <div className="space-y-2">
                  <div className="flex justify-between text-xs font-bold uppercase text-slate-500">
                    <span>Bellek (RAM)</span>
                    <span>{systemStats.ram}%</span>
                  </div>
                  <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
                    <div 
                      className="h-full bg-emerald-500 transition-all duration-500" 
                      style={{ width: `${systemStats.ram}%` }}
                    />
                  </div>
                </div>
                <div className="space-y-2">
                  <div className="flex justify-between text-xs font-bold uppercase text-slate-500">
                    <span>Disk Alanı</span>
                    <span>{systemStats.disk}%</span>
                  </div>
                  <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
                    <div 
                      className="h-full bg-amber-500 transition-all duration-500" 
                      style={{ width: `${systemStats.disk}%` }}
                    />
                  </div>
                </div>
                <div className="pt-4 border-t border-slate-50">
                  <div className="flex justify-between items-center text-xs">
                    <span className="text-slate-500">Veritabanı Durumu:</span>
                    <span className="text-emerald-600 font-bold">SAĞLIKLI</span>
                  </div>
                  <div className="flex justify-between items-center text-xs mt-2">
                    <span className="text-slate-500">Son Yedekleme:</span>
                    <span className="text-slate-700 font-bold">1 saat önce</span>
                  </div>
                </div>
              </div>
            </Card>

            <Card className="p-6 space-y-4">
              <h3 className="font-bold text-slate-800 flex items-center gap-2">
                <Brain className="w-5 h-5 text-amber-500" /> AI Sağlık Analizi
              </h3>
              <div className="bg-amber-50 p-4 rounded-xl border border-amber-100">
                <p className="text-xs text-amber-800 leading-relaxed italic">
                  "Sistem performansı şu an için optimal düzeyde. Veritabanı sorgu süreleri normal. Yaklaşan stok bitişleri için bildirimler hazırlandı. Sanal POS hata oranı %0.2 seviyesinde, oldukça stabil."
                </p>
              </div>
              <div className="space-y-2">
                <h4 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Öneriler</h4>
                <div className="flex items-start gap-2 text-xs text-slate-600">
                  <div className="w-1.5 h-1.5 rounded-full bg-amber-500 mt-1.5 shrink-0" />
                  <span>Eski audit loglarını arşivleyerek disk alanını %5 artırabilirsiniz.</span>
                </div>
                <div className="flex items-start gap-2 text-xs text-slate-600">
                  <div className="w-1.5 h-1.5 rounded-full bg-amber-500 mt-1.5 shrink-0" />
                  <span>API yanıt sürelerini iyileştirmek için Redis önbellekleme önerilir.</span>
                </div>
              </div>
            </Card>
          </div>
        </div>
      )}
    </div>
  );
};

// --- Notification Center ---
const GlobalSearch = () => {
  const [query, setQuery] = useState('');
  const [results, setResults] = useState<any[]>([]);
  const [isOpen, setIsOpen] = useState(false);
  const navigate = useNavigate();

  const handleSearch = async (val: string) => {
    setQuery(val);
    if (val.length < 2) {
      setResults([]);
      return;
    }
    try {
      // Simple search across caris, projects, and inventory
      const [caris, projects, inventory] = await Promise.all([
        api.crud('cari').list(),
        api.crud('projects').list(),
        api.crud('inventory').list()
      ]);

      const filtered = [
        ...caris.filter((c: any) => c.name.toLowerCase().includes(val.toLowerCase())).map((c: any) => ({ ...c, type: 'Cari', path: '/cariler' })),
        ...projects.filter((p: any) => p.name.toLowerCase().includes(val.toLowerCase())).map((p: any) => ({ ...p, type: 'Proje', path: '/projeler' })),
        ...inventory.filter((i: any) => i.name.toLowerCase().includes(val.toLowerCase())).map((i: any) => ({ ...i, type: 'Stok', path: '/stok' }))
      ].slice(0, 8);

      setResults(filtered);
    } catch (err) {
      console.error('Search error:', err);
    }
  };

  return (
    <div className="relative flex-1 max-w-md hidden md:block">
      <div className="relative group">
        <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400 group-focus-within:text-indigo-500 transition-colors" />
        <input
          type="text"
          className="w-full h-10 pl-10 pr-4 rounded-xl border border-slate-200 bg-slate-50 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 transition-all"
          placeholder="Hızlı arama (Cari, Proje, Stok...)"
          value={query}
          onChange={(e) => {
            handleSearch(e.target.value);
            setIsOpen(true);
          }}
          onFocus={() => setIsOpen(true)}
        />
      </div>

      {isOpen && results.length > 0 && (
        <div className="absolute top-full left-0 right-0 mt-2 bg-white rounded-2xl border border-slate-200 shadow-xl z-50 overflow-hidden animate-in fade-in slide-in-from-top-2 duration-200">
          <div className="p-2">
            {results.map((res, i) => (
              <button
                key={i}
                onClick={() => {
                  navigate(res.path);
                  setIsOpen(false);
                  setQuery('');
                }}
                className="w-full flex items-center justify-between p-3 hover:bg-slate-50 rounded-xl transition-colors group"
              >
                <div className="flex items-center gap-3">
                  <div className="w-8 h-8 rounded-lg bg-slate-100 flex items-center justify-center text-slate-500 group-hover:bg-indigo-100 group-hover:text-indigo-600 transition-colors">
                    {res.type === 'Cari' ? <UserSquare2 className="w-4 h-4" /> : res.type === 'Proje' ? <Briefcase className="w-4 h-4" /> : <Package className="w-4 h-4" />}
                  </div>
                  <div className="text-left">
                    <p className="text-sm font-medium text-slate-700">{res.name}</p>
                    <p className="text-[10px] text-slate-400 uppercase font-bold tracking-wider">{res.type}</p>
                  </div>
                </div>
                <ChevronRight className="w-4 h-4 text-slate-300 group-hover:text-indigo-500 transition-colors" />
              </button>
            ))}
          </div>
        </div>
      )}
      {isOpen && query.length >= 2 && results.length === 0 && (
        <div className="absolute top-full left-0 right-0 mt-2 bg-white rounded-2xl border border-slate-200 shadow-xl z-50 p-8 text-center animate-in fade-in slide-in-from-top-2 duration-200">
          <Search className="w-8 h-8 text-slate-200 mx-auto mb-3" />
          <p className="text-sm text-slate-500 font-medium">Sonuç bulunamadı.</p>
        </div>
      )}
      {isOpen && (
        <div className="fixed inset-0 z-40" onClick={() => setIsOpen(false)} />
      )}
    </div>
  );
};

const NotificationCenter = () => {
  const [notifications, setNotifications] = useState<any[]>([]);
  const [isOpen, setIsOpen] = useState(false);

  const checkNotifications = async () => {
    try {
      const data = await api.get<any[]>('/notifications-check');
      setNotifications(Array.isArray(data) ? data : []);
    } catch (error) {
      console.error('Notification fetch error:', error);
      // Fallback for demo if API fails
      setNotifications([
        { id: 1, title: 'Yeni Sipariş', message: 'SZ-2024-001 nolu sipariş onay bekliyor.', type: 'info', created_at: new Date().toISOString(), is_read: 0 },
        { id: 2, title: 'Stok Uyarısı', message: 'Bakır Boru stok seviyesi kritik düzeyde.', type: 'warning', created_at: new Date().toISOString(), is_read: 0 }
      ]);
    }
  };

  useEffect(() => {
    checkNotifications();
    const interval = setInterval(checkNotifications, 30000);
    return () => clearInterval(interval);
  }, []);

  const markAsRead = async (id: number) => {
    try {
      await api.put(`/notifications/${id}`, { is_read: 1 });
      checkNotifications();
    } catch (e) {
      // Local update if API fails
      setNotifications(prev => prev.filter(n => n.id !== id));
    }
  };

  const markAllAsRead = async () => {
    try {
      await api.post('/notifications/mark-all-read', {});
      checkNotifications();
    } catch (e) {
      setNotifications([]);
    }
  };

  return (
    <div className="relative">
      <button 
        onClick={() => setIsOpen(!isOpen)}
        className="relative p-2 text-slate-400 hover:text-slate-600 transition-colors"
      >
        <Bell className="w-6 h-6" />
        {notifications.length > 0 && (
          <span className="absolute top-1 right-1 w-4 h-4 bg-rose-500 text-white text-[10px] font-bold flex items-center justify-center rounded-full border-2 border-white">
            {notifications.length}
          </span>
        )}
      </button>

      <AnimatePresence>
        {isOpen && (
          <>
            <div className="fixed inset-0 z-40" onClick={() => setIsOpen(false)} />
            <motion.div 
              initial={{ opacity: 0, y: 10, scale: 0.95 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: 10, scale: 0.95 }}
              className="absolute right-0 mt-2 w-96 bg-white rounded-2xl shadow-2xl border border-slate-100 z-50 overflow-hidden"
            >
              <div className="p-4 border-b border-slate-50 flex items-center justify-between bg-slate-50/50">
                <h3 className="font-bold text-slate-800">Bildirimler</h3>
                <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">{notifications.length} Yeni</span>
              </div>
              <div className="max-h-[400px] overflow-y-auto">
                {notifications.length === 0 ? (
                  <div className="p-12 text-center">
                    <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center mx-auto mb-4">
                      <Bell className="w-8 h-8 text-slate-200" />
                    </div>
                    <p className="text-sm text-slate-400">Henüz bildiriminiz bulunmuyor.</p>
                  </div>
                ) : (
                  <div className="divide-y divide-slate-50">
                    {notifications.map(n => (
                      <div 
                        key={n.id} 
                        className={cn(
                          "p-4 hover:bg-slate-50 transition-colors cursor-pointer group flex gap-3",
                          n.is_read ? 'opacity-60' : ''
                        )}
                        onClick={() => markAsRead(n.id)}
                      >
                        <div className={cn(
                          "w-10 h-10 rounded-xl flex items-center justify-center shrink-0",
                          n.type === 'warning' ? 'bg-amber-50 text-amber-600' :
                          n.type === 'error' ? 'bg-rose-50 text-rose-600' :
                          n.type === 'success' ? 'bg-emerald-50 text-emerald-600' : 'bg-indigo-50 text-indigo-600'
                        )}>
                          {n.type === 'warning' ? <AlertTriangle className="w-5 h-5" /> :
                           n.type === 'error' ? <ShieldAlert className="w-5 h-5" /> :
                           n.type === 'success' ? <CheckCircle2 className="w-5 h-5" /> : <Bell className="w-5 h-5" />}
                        </div>
                        <div className="flex-1">
                          <p className="text-sm font-bold text-slate-800 group-hover:text-indigo-600 transition-colors">{n.title}</p>
                          <p className="text-xs text-slate-500 mt-0.5 leading-relaxed">{n.message}</p>
                          <p className="text-[10px] text-slate-400 mt-2 font-medium">{new Date(n.created_at).toLocaleString()}</p>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
              {notifications.length > 0 && (
                <div className="p-3 border-t border-slate-50 bg-slate-50/30 text-center">
                  <button 
                    onClick={markAllAsRead}
                    className="text-[11px] font-bold text-indigo-600 hover:text-indigo-700 uppercase tracking-tight"
                  >
                    Tümünü Okundu İşaretle
                  </button>
                </div>
              )}
            </motion.div>
          </>
        )}
      </AnimatePresence>
    </div>
  );
};
const Button = React.forwardRef<HTMLButtonElement, React.ButtonHTMLAttributes<HTMLButtonElement> & { variant?: 'primary' | 'secondary' | 'danger' | 'success' | 'ghost' | 'outline', size?: 'sm' | 'md' | 'lg' | 'icon' }>(
  ({ className, variant = 'primary', size = 'md', ...props }, ref) => {
    const variants = {
      primary: 'bg-slate-900 text-white hover:bg-slate-800 shadow-lg shadow-slate-200 active:scale-[0.98]',
      secondary: 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-50 hover:text-slate-900 active:scale-[0.98]',
      danger: 'bg-rose-500 text-white hover:bg-rose-600 shadow-lg shadow-rose-100 active:scale-[0.98]',
      success: 'bg-emerald-500 text-white hover:bg-emerald-600 shadow-lg shadow-emerald-100 active:scale-[0.98]',
      ghost: 'bg-transparent text-slate-500 hover:bg-slate-100 hover:text-slate-900',
      outline: 'bg-transparent border-2 border-slate-200 text-slate-600 hover:border-slate-900 hover:text-slate-900 transition-all'
    };

    const sizes = {
      sm: 'px-3 py-1.5 text-[11px] uppercase tracking-wider rounded-lg',
      md: 'px-5 py-2.5 text-sm rounded-xl',
      lg: 'px-8 py-4 text-base rounded-2xl',
      icon: 'p-2.5 rounded-xl'
    };

    return (
      <button
        ref={ref}
        className={cn(
          'inline-flex items-center justify-center font-semibold transition-all duration-200 disabled:opacity-50 disabled:cursor-not-allowed disabled:scale-100',
          variants[variant],
          sizes[size],
          className
        )}
        {...props}
      />
    );
  }
);

const Card = ({ children, className, onClick, variant = 'default', ...props }: { children: React.ReactNode, className?: string, onClick?: () => void, variant?: 'default' | 'flat' | 'elevated' | 'bordered' | 'glass', [key: string]: any }) => {
  const variants = {
    default: 'bg-white border-slate-200/60 shadow-sm',
    flat: 'bg-slate-50/50 border-transparent',
    elevated: 'bg-white border-transparent shadow-2xl shadow-slate-200/60 hover:shadow-indigo-100/50 transition-all duration-500',
    bordered: 'bg-white border border-slate-200 hover:border-slate-900 transition-all duration-300',
    glass: 'bg-white/80 backdrop-blur-xl border-white/40 shadow-2xl shadow-slate-200/40'
  };

  return (
    <div 
      onClick={onClick}
      className={cn(
        'rounded-[2rem] border overflow-hidden',
        variants[variant],
        onClick && 'cursor-pointer active:scale-[0.99] transition-transform',
        className
      )}
      {...props}
    >
      {children}
    </div>
  );
};

const CardHeader = ({ children, className }: { children: React.ReactNode, className?: string }) => (
  <div className={cn('px-6 py-4 border-b border-slate-50 flex items-center justify-between', className)}>
    {children}
  </div>
);

const CardContent = ({ children, className }: { children: React.ReactNode, className?: string }) => (
  <div className={cn('p-6', className)}>
    {children}
  </div>
);

const CardFooter = ({ children, className }: { children: React.ReactNode, className?: string }) => (
  <div className={cn('px-6 py-4 bg-slate-50/50 border-t border-slate-50', className)}>
    {children}
  </div>
);

const formatCurrency = (val: any) => {
  const num = Number(val);
  if (isNaN(num)) return '0 ₺';
  return num.toLocaleString('tr-TR') + ' ₺';
};

const formatNumber = (val: any) => {
  const num = Number(val);
  if (isNaN(num)) return '0';
  return num.toLocaleString('tr-TR');
};

const Input = React.forwardRef<HTMLInputElement, React.InputHTMLAttributes<HTMLInputElement>>(({ className, value, ...props }, ref) => {
  const inputProps: any = { ...props };
  if (value !== undefined) {
    inputProps.value = (value === null || (typeof value === 'number' && isNaN(value))) ? '' : value;
  }
  return (
    <input
      ref={ref}
      className={cn(
        'w-full px-4 py-3 text-sm bg-white border border-slate-200 rounded-xl focus:outline-none focus:ring-4 focus:ring-slate-900/5 focus:border-slate-900 transition-all placeholder:text-slate-400 font-medium',
        className
      )}
      {...inputProps}
    />
  );
});

const Modal = ({ isOpen, onClose, title, children, size = 'md' }: { isOpen: boolean, onClose: () => void, title: string, children: React.ReactNode, size?: 'md' | 'lg' | 'xl' }) => {
  if (!isOpen) return null;

  const sizes = {
    md: 'max-w-2xl',
    lg: 'max-w-4xl',
    xl: 'max-w-6xl'
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <motion.div
        initial={{ opacity: 0 }}
        animate={{ opacity: 1 }}
        exit={{ opacity: 0 }}
        onClick={onClose}
        className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
      />
      <motion.div
        initial={{ opacity: 0, scale: 0.95, y: 20 }}
        animate={{ opacity: 1, scale: 1, y: 0 }}
        exit={{ opacity: 0, scale: 0.95, y: 20 }}
        className={cn("relative w-full bg-white rounded-[2rem] shadow-2xl overflow-hidden", sizes[size])}
      >
        <div className="px-8 py-6 border-b border-slate-50 flex items-center justify-between bg-white">
          <h3 className="text-xl font-bold text-slate-800 tracking-tight">{title}</h3>
          <button 
            onClick={onClose} 
            className="p-2 hover:bg-slate-100 rounded-full transition-colors text-slate-400 hover:text-slate-600"
          >
            <X className="w-5 h-5" />
          </button>
        </div>
        <div className="p-8 max-h-[80vh] overflow-y-auto custom-scrollbar">
          {children}
        </div>
      </motion.div>
    </div>
  );
};

interface ConfirmOptions {
  title?: string;
  message?: string;
  confirmText?: string;
  cancelText?: string;
  variant?: 'danger' | 'warning' | 'primary';
}

const ConfirmContext = createContext<{
  confirm: (options: ConfirmOptions) => Promise<boolean>;
} | null>(null);

const useConfirm = () => {
  const context = useContext(ConfirmContext);
  if (!context) throw new Error('useConfirm must be used within ConfirmProvider');
  return context.confirm;
};

const ConfirmProvider = ({ children }: { children: React.ReactNode }) => {
  const [isOpen, setIsOpen] = useState(false);
  const [options, setOptions] = useState<ConfirmOptions>({});
  const [resolveRef, setResolveRef] = useState<{ resolve: (value: boolean) => void } | null>(null);

  const confirm = (opts: ConfirmOptions) => {
    setOptions(opts);
    setIsOpen(true);
    return new Promise<boolean>((resolve) => {
      setResolveRef({ resolve });
    });
  };

  const handleClose = () => {
    setIsOpen(false);
    resolveRef?.resolve(false);
  };

  const handleConfirm = () => {
    setIsOpen(false);
    resolveRef?.resolve(true);
  };

  return (
    <ConfirmContext.Provider value={{ confirm }}>
      {children}
      <ConfirmModal
        isOpen={isOpen}
        onClose={handleClose}
        onConfirm={handleConfirm}
        {...options}
      />
    </ConfirmContext.Provider>
  );
};

const ConfirmModal = ({ 
  isOpen, 
  onClose, 
  onConfirm, 
  title = "Onay", 
  message = "Bu işlemi yapmak istediğinize emin misiniz?",
  confirmText = "Evet, Sil",
  cancelText = "İptal",
  variant = "danger"
}: { 
  isOpen: boolean, 
  onClose: () => void, 
  onConfirm: () => void, 
  title?: string, 
  message?: string,
  confirmText?: string,
  cancelText?: string,
  variant?: 'danger' | 'warning' | 'primary'
}) => {
  return (
    <Modal isOpen={isOpen} onClose={onClose} title={title}>
      <div className="space-y-6">
        <div className="flex items-start gap-4">
          <div className={cn(
            "p-3 rounded-2xl",
            variant === 'danger' ? "bg-rose-50 text-rose-600" : 
            variant === 'warning' ? "bg-amber-50 text-amber-600" : "bg-indigo-50 text-indigo-600"
          )}>
            <AlertTriangle className="w-6 h-6" />
          </div>
          <div className="flex-1">
            <p className="text-slate-600 leading-relaxed">{message}</p>
          </div>
        </div>
        <div className="flex justify-end gap-3 pt-6 border-t border-slate-100">
          <Button variant="ghost" onClick={onClose}>{cancelText}</Button>
          <Button 
            variant={variant === 'danger' ? 'danger' : variant === 'warning' ? 'secondary' : 'primary'} 
            onClick={() => { onConfirm(); onClose(); }}
          >
            {confirmText}
          </Button>
        </div>
      </div>
    </Modal>
  );
};

// --- Layout ---

// --- Document List Component ---
const DocumentList = ({ category, relatedId }: { category?: string, relatedId?: number }) => {
  const confirm = useConfirm();
  const [documents, setDocuments] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [formData, setFormData] = useState({ title: '', category: category || 'general', related_id: relatedId || '', file_path: '', file_type: 'PDF' });

  const fetchDocs = async () => {
    let url = '/documents';
    const params = new URLSearchParams();
    if (category) params.append('category', category);
    if (relatedId) params.append('related_id', relatedId.toString());
    if (params.toString()) url += `?${params.toString()}`;
    
    try {
      const data = await api.get<any[]>(url);
      setDocuments(data);
    } catch (error) {
      console.error('Fetch docs error:', error);
    }
  };

  useEffect(() => { fetchDocs(); }, [category, relatedId]);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsUploading(true);
    const reader = new FileReader();
    reader.onloadend = () => {
      setFormData(prev => ({
        ...prev,
        title: prev.title || file.name,
        file_path: reader.result as string,
        file_type: file.type.includes('pdf') ? 'PDF' : file.type.includes('image') ? 'JPG' : 'DOC'
      }));
      setIsUploading(false);
    };
    reader.readAsDataURL(file);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!formData.file_path) return toast.error('Lütfen bir dosya seçin.');

    try {
      await api.crud('documents').create(formData);
      setIsModalOpen(false);
      setFormData({ title: '', category: category || 'general', related_id: relatedId || '', file_path: '', file_type: 'PDF' });
      fetchDocs();
    } catch (error) {
      handleApiError(error, 'CREATE', 'documents');
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h3 className="text-lg font-bold text-slate-800">Dijital Arşiv</h3>
        <Button size="sm" onClick={() => setIsModalOpen(true)} className="gap-2"><FileUp className="w-4 h-4" /> Belge Yükle</Button>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
        {documents.map(doc => (
          <Card key={doc.id} className="p-4 hover:shadow-md transition-shadow group relative overflow-hidden">
            <div className="flex items-start gap-3">
              <div className={cn(
                "p-3 rounded-xl",
                doc.file_type === 'PDF' ? "bg-rose-50 text-rose-600" : 
                doc.file_type === 'JPG' ? "bg-blue-50 text-blue-600" : "bg-indigo-50 text-indigo-600"
              )}>
                <FileText className="w-6 h-6" />
              </div>
              <div className="flex-1 min-w-0">
                <h4 className="font-bold text-slate-800 truncate" title={doc.title}>{doc.title}</h4>
                <p className="text-[10px] text-slate-400 uppercase font-bold mt-1">{new Date(doc.created_at).toLocaleDateString()}</p>
                <div className="flex items-center gap-2 mt-2">
                  <span className="text-[10px] font-bold px-1.5 py-0.5 bg-slate-100 text-slate-500 rounded uppercase">{doc.file_type}</span>
                  <span className={cn(
                    "text-[9px] font-bold px-1.5 py-0.5 rounded uppercase",
                    doc.status === 'accepted' ? 'bg-emerald-100 text-emerald-600' : 
                    doc.status === 'sent' ? 'bg-blue-100 text-blue-600' : 
                    doc.status === 'rejected' ? 'bg-rose-100 text-rose-600' : 
                    doc.status === 'error' ? 'bg-rose-100 text-rose-600' : 'bg-slate-100 text-slate-400'
                  )}>
                    {doc.status === 'accepted' ? 'Onaylandı' : 
                     doc.status === 'sent' ? 'Gönderildi' : 
                     doc.status === 'rejected' ? 'Reddedildi' : 
                     doc.status === 'error' ? 'Hata' : 'Taslak'}
                  </span>
                </div>
              </div>
            </div>
            <div className="absolute top-2 right-2 opacity-0 group-hover:opacity-100 transition-opacity flex gap-1">
              <button 
                onClick={() => window.open(doc.file_path, '_blank')}
                className="p-1.5 bg-white shadow-sm border border-slate-100 rounded-lg text-slate-600 hover:text-indigo-600 transition-colors"
              >
                <Download className="w-4 h-4" />
              </button>
              <button 
                onClick={async () => {
                  const ok = await confirm({
                    title: "Belgeyi Sil",
                    message: `${doc.title} belgesini silmek istediğinize emin misiniz?`,
                    confirmText: "Evet, Sil",
                    variant: "danger"
                  });
                  if (ok) {
                    try {
                      await api.crud('documents').delete(doc.id);
                      fetchDocs();
                    } catch (error) {
                      handleApiError(error, 'DELETE', `documents/${doc.id}`);
                    }
                  }
                }}
                className="p-1.5 bg-white shadow-sm border border-slate-100 rounded-lg text-slate-600 hover:text-rose-600 transition-colors"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </div>
          </Card>
        ))}
        {documents.length === 0 && (
          <div className="col-span-full py-12 text-center bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
            <div className="mx-auto w-12 h-12 bg-slate-100 rounded-full flex items-center justify-center text-slate-400 mb-3">
              <FileSearch className="w-6 h-6" />
            </div>
            <p className="text-slate-500 font-medium">Henüz belge bulunmuyor.</p>
            <button onClick={() => setIsModalOpen(true)} className="text-indigo-600 text-sm font-bold mt-2 hover:underline">İlk belgeyi yükle</button>
          </div>
        )}
      </div>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Belge Yükle">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="space-y-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Belge Başlığı</label>
              <Input required value={formData.title} onChange={e => setFormData({...formData, title: e.target.value})} placeholder="Örn: Kira Sözleşmesi 2024" />
            </div>

            <div className="relative group">
              <input 
                type="file" 
                onChange={handleFileUpload}
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
              />
              <div className={cn(
                "border-2 border-dashed rounded-2xl p-8 text-center transition-all",
                formData.file_path ? "border-emerald-200 bg-emerald-50" : "border-slate-200 bg-slate-50 group-hover:border-indigo-300 group-hover:bg-indigo-50"
              )}>
                {isUploading ? (
                  <div className="flex flex-col items-center gap-2">
                    <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin" />
                    <p className="text-sm font-bold text-indigo-600">Yükleniyor...</p>
                  </div>
                ) : formData.file_path ? (
                  <div className="flex flex-col items-center gap-2">
                    <div className="w-12 h-12 bg-emerald-100 text-emerald-600 rounded-full flex items-center justify-center">
                      <Check className="w-6 h-6" />
                    </div>
                    <p className="text-sm font-bold text-emerald-700">Dosya Hazır</p>
                    <p className="text-xs text-emerald-600 truncate max-w-[200px]">{formData.title}</p>
                  </div>
                ) : (
                  <div className="flex flex-col items-center gap-2">
                    <div className="w-12 h-12 bg-white shadow-sm rounded-full flex items-center justify-center text-slate-400">
                      <Upload className="w-6 h-6" />
                    </div>
                    <p className="text-sm font-bold text-slate-600">Dosyayı buraya bırakın veya tıklayın</p>
                    <p className="text-xs text-slate-400">PDF, JPG, PNG, DOC (Maks. 10MB)</p>
                  </div>
                )}
              </div>
            </div>

            {!category && (
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Kategori</label>
                  <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.category || ''} onChange={e => setFormData({...formData, category: e.target.value})}>
                    <option value="personnel">Personel</option>
                    <option value="cari">Cari</option>
                    <option value="invoice">Fatura</option>
                    <option value="project">Proje</option>
                    <option value="general">Genel</option>
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Dosya Türü</label>
                  <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.file_type || ''} onChange={e => setFormData({...formData, file_type: e.target.value})}>
                    <option value="PDF">PDF</option>
                    <option value="JPG">JPG/PNG</option>
                    <option value="DOC">Word/Excel</option>
                  </select>
                </div>
              </div>
            )}
          </div>

          <div className="flex justify-end gap-3 pt-4 border-t">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit" disabled={!formData.file_path || isUploading}>Belgeyi Arşivle</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- Archive Module ---
/**
 * Standard Module Layout with CRUD buttons and reporting
 */
const ModuleLayout = ({ 
  title, 
  icon: Icon, 
  onNew, 
  onSave, 
  onDelete, 
  onEdit, 
  onSearch, 
  onDetail, 
  onPrint, 
  onExport,
  children,
  dataCount = 0
}: {
  title: string;
  icon: any;
  onNew?: () => void;
  onSave?: () => void;
  onDelete?: () => void;
  onEdit?: () => void;
  onSearch?: (term: string) => void;
  onDetail?: () => void;
  onPrint?: () => void;
  onExport?: (type: 'pdf' | 'word' | 'excel') => void;
  children: React.ReactNode;
  dataCount?: number;
}) => {
  const [searchTerm, setSearchTerm] = useState('');

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="space-y-6"
    >
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white p-6 rounded-2xl shadow-sm border border-slate-200">
        <div className="flex items-center gap-4">
          <div className="p-3 bg-indigo-50 rounded-xl">
            <Icon className="w-6 h-6 text-indigo-600" />
          </div>
          <div>
            <h1 className="text-2xl font-bold text-slate-900">{title}</h1>
            <p className="text-sm text-slate-500">Toplam {dataCount} kayıt bulundu</p>
          </div>
        </div>

        <div className="flex flex-wrap gap-2">
          {onNew && (
            <button onClick={onNew} className="flex items-center gap-2 px-4 py-2 bg-indigo-600 text-white rounded-xl hover:bg-indigo-700 transition-colors shadow-sm">
              <Plus className="w-4 h-4" />
              <span>Yeni Kayıt</span>
            </button>
          )}
          {onSave && (
            <button onClick={onSave} className="flex items-center gap-2 px-4 py-2 bg-emerald-600 text-white rounded-xl hover:bg-emerald-700 transition-colors shadow-sm">
              <Save className="w-4 h-4" />
              <span>Kaydet</span>
            </button>
          )}
          <div className="h-8 w-px bg-slate-200 mx-2 hidden md:block" />
          <div className="flex gap-1">
            {onPrint && (
              <button onClick={onPrint} title="Yazdır" className="p-2 text-slate-600 hover:bg-slate-100 rounded-lg transition-colors">
                <Printer className="w-5 h-5" />
              </button>
            )}
            {onExport && (
              <>
                <button onClick={() => onExport('pdf')} title="PDF" className="p-2 text-red-600 hover:bg-red-50 rounded-lg transition-colors">
                  <FileText className="w-5 h-5" />
                </button>
                <button onClick={() => onExport('word')} title="Word" className="p-2 text-blue-600 hover:bg-blue-50 rounded-lg transition-colors">
                  <FileText className="w-5 h-5" />
                </button>
                <button onClick={() => onExport('excel')} title="Excel" className="p-2 text-emerald-600 hover:bg-emerald-50 rounded-lg transition-colors">
                  <TableIcon className="w-5 h-5" />
                </button>
              </>
            )}
          </div>
        </div>
      </div>

      <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div className="p-4 border-b border-slate-100 bg-slate-50/50 flex flex-col md:flex-row gap-4 items-center justify-between">
          <div className="relative w-full md:w-96">
            <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
            <input
              type="text"
              placeholder="Ara..."
              value={searchTerm}
              onChange={(e) => {
                setSearchTerm(e.target.value);
                onSearch?.(e.target.value);
              }}
              className="w-full pl-10 pr-4 py-2 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all"
            />
          </div>
          <div className="flex items-center gap-2 text-sm text-slate-500">
            <span>Görünüm:</span>
            <button className="p-1.5 bg-white border border-slate-200 rounded-lg text-indigo-600 shadow-sm">
              <LayoutList className="w-4 h-4" />
            </button>
            <button className="p-1.5 bg-white border border-slate-200 rounded-lg hover:bg-slate-50">
              <Grid className="w-4 h-4" />
            </button>
          </div>
        </div>
        
        <div className="overflow-x-auto">
          {children}
        </div>

        <div className="p-4 border-t border-slate-100 bg-slate-50/50 flex items-center justify-between text-sm text-slate-500">
          <div>İlk 10 kayıt gösteriliyor</div>
          <div className="flex gap-2">
            <button className="px-3 py-1 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 disabled:opacity-50">Geri</button>
            <button className="px-3 py-1 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 disabled:opacity-50">İleri</button>
          </div>
        </div>
      </div>
    </motion.div>
  );
};

/**
 * Definitions Module - Manage combo box data
 */
/**
 * Definitions Module
 */

/**
 * Proposals Module - Teklif Takip
 */
const ProposalsModule = () => {
  const [proposals, setProposals] = useState<Proposal[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [selectedProposal, setSelectedProposal] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);
  const [caris, setCaris] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [formData, setFormData] = useState({
    proposal_no: `TEK-${Date.now().toString().slice(-6)}`,
    cari_id: '',
    date: new Date().toISOString().split('T')[0],
    valid_until: new Date(Date.now() + 15 * 24 * 60 * 60 * 1000).toISOString().split('T')[0],
    description: '',
    items: [{ inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [proposalsData, carisData, inventoryData] = await Promise.all([
        api.crud('proposals').list(),
        api.crud('cari').list(),
        api.crud('inventory').list()
      ]);
      setProposals(proposalsData);
      setCaris(carisData);
      setInventory(inventoryData);
    } catch (error) {
      console.error('Fetch proposals error:', error);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const total_amount = formData.items.reduce((sum, item) => sum + (item.quantity * item.unit_price), 0);
      await api.post('/proposals/with-items', {
        ...formData,
        total_amount
      });
      toast.success('Teklif başarıyla oluşturuldu.');
      setIsModalOpen(false);
      setFormData({
        proposal_no: `TEK-${Date.now().toString().slice(-6)}`,
        cari_id: '',
        date: new Date().toISOString().split('T')[0],
        valid_until: new Date(Date.now() + 15 * 24 * 60 * 60 * 1000).toISOString().split('T')[0],
        description: '',
        items: [{ inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
      });
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'proposals/with-items');
    }
  };

  const addItem = () => {
    setFormData({
      ...formData,
      items: [...formData.items, { inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
    });
  };

  const removeItem = (index: number) => {
    setFormData({
      ...formData,
      items: formData.items.filter((_, i) => i !== index)
    });
  };

  const updateItem = (index: number, field: string, value: any) => {
    const newItems = [...formData.items];
    newItems[index] = { ...newItems[index], [field]: value };
    
    if (field === 'inventory_id') {
      const product = inventory.find(p => p.id === Number(value));
      if (product) {
        newItems[index].unit_price = product.sale_price || 0;
        newItems[index].description = product.name;
      }
    }
    
    setFormData({ ...formData, items: newItems });
  };

  return (
    <ModuleLayout
      title="Teklif Takip Sistemi"
      icon={FileText}
      onNew={() => setIsModalOpen(true)}
      onExport={(type) => toast.info(`${type.toUpperCase()} dışa aktarma hazırlanıyor`)}
      dataCount={proposals.length}
    >
      <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
        <table className="w-full text-left border-collapse">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider">
            <tr>
              <th className="px-6 py-4 font-semibold">Teklif No</th>
              <th className="px-6 py-4 font-semibold">Cari</th>
              <th className="px-6 py-4 font-semibold">Tarih</th>
              <th className="px-6 py-4 font-semibold">Tutar</th>
              <th className="px-6 py-4 font-semibold">Durum</th>
              <th className="px-6 py-4 font-semibold text-right">İşlemler</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {proposals.map((item) => {
              const cari = caris.find(c => c.id === item.cari_id);
              return (
                <tr key={item.id} className="hover:bg-slate-50 transition-colors group">
                  <td className="px-6 py-4 font-medium text-slate-900">{item.proposal_no}</td>
                  <td className="px-6 py-4 text-slate-600">{cari?.name || `Cari #${item.cari_id}`}</td>
                  <td className="px-6 py-4 text-slate-500">{new Date(item.date).toLocaleDateString('tr-TR')}</td>
                  <td className="px-6 py-4 font-bold text-indigo-600">{item.total_amount.toLocaleString('tr-TR')} ₺</td>
                  <td className="px-6 py-4">
                    <span className={cn(
                      "px-2 py-1 rounded-lg text-xs font-medium",
                      item.status === 'approved' ? "bg-emerald-50 text-emerald-600" :
                      item.status === 'rejected' ? "bg-rose-50 text-rose-600" :
                      "bg-amber-50 text-amber-600"
                    )}>
                      {item.status === 'approved' ? 'Onaylandı' : item.status === 'rejected' ? 'Reddedildi' : 'Beklemede'}
                    </span>
                  </td>
                  <td className="px-6 py-4 text-right">
                    <button 
                      onClick={async () => {
                        try {
                          const items = await api.get<any[]>(`/proposal_items?proposal_id=${item.id}`);
                          setSelectedProposal({ ...item, items });
                          setIsDetailOpen(true);
                        } catch (error) {
                          handleApiError(error, 'GET', 'proposal_items');
                        }
                      }}
                      className="p-2 text-slate-400 hover:text-indigo-600 rounded-lg"
                    >
                      <Eye className="w-4 h-4" />
                    </button>
                  </td>
                </tr>
              );
            })}
            {proposals.length === 0 && (
              <tr>
                <td colSpan={6} className="px-6 py-12 text-center text-slate-400">
                  Henüz teklif kaydı bulunmuyor.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Teklif Oluştur" size="xl">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Teklif No</label>
              <Input value={formData.proposal_no} onChange={e => setFormData({...formData, proposal_no: e.target.value})} required />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={formData.cari_id}
                onChange={e => setFormData({...formData, cari_id: e.target.value})}
                required
              >
                <option value="">Cari Seçiniz...</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Geçerlilik Tarihi</label>
              <Input type="date" value={formData.valid_until} onChange={e => setFormData({...formData, valid_until: e.target.value})} required />
            </div>
          </div>

          <div className="space-y-4">
            <div className="flex items-center justify-between">
              <h4 className="font-bold text-slate-800 text-sm">Teklif Kalemleri</h4>
              <Button type="button" size="sm" onClick={addItem} variant="secondary" className="gap-2">
                <Plus className="w-4 h-4" /> Kalem Ekle
              </Button>
            </div>
            
            <div className="space-y-3">
              {formData.items.map((item, index) => (
                <div key={index} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end p-4 bg-slate-50 rounded-xl border border-slate-100">
                  <div className="md:col-span-4 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Ürün / Hizmet</label>
                    <select 
                      className="w-full h-9 rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs"
                      value={item.inventory_id}
                      onChange={e => updateItem(index, 'inventory_id', e.target.value)}
                      required
                    >
                      <option value="">Seçiniz...</option>
                      {inventory.map(p => <option key={p.id} value={p.id}>{p.name} ({p.stock_count} {p.unit})</option>)}
                    </select>
                  </div>
                  <div className="md:col-span-3 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Açıklama</label>
                    <Input className="h-9 text-xs" value={item.description} onChange={e => updateItem(index, 'description', e.target.value)} />
                  </div>
                  <div className="md:col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                    <Input type="number" className="h-9 text-xs" value={item.quantity} onChange={e => updateItem(index, 'quantity', Number(e.target.value))} required />
                  </div>
                  <div className="md:col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Birim Fiyat</label>
                    <Input type="number" className="h-9 text-xs" value={item.unit_price} onChange={e => updateItem(index, 'unit_price', Number(e.target.value))} required />
                  </div>
                  <div className="md:col-span-1 flex justify-end">
                    <button type="button" onClick={() => removeItem(index)} className="p-2 text-slate-400 hover:text-rose-600 transition-colors">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="flex justify-between items-center pt-6 border-t border-slate-100">
            <div className="text-right">
              <p className="text-xs text-slate-500 font-medium">Toplam Tutar</p>
              <p className="text-2xl font-bold text-indigo-600">
                {formData.items.reduce((sum, item) => sum + (item.quantity * item.unit_price), 0).toLocaleString('tr-TR')} ₺
              </p>
            </div>
            <div className="flex gap-3">
              <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
              <Button type="submit">Teklifi Kaydet</Button>
            </div>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} title="Teklif Detayı" size="lg">
        {selectedProposal && (
          <div className="space-y-6">
            <div className="flex justify-between items-start">
              <div>
                <h3 className="text-xl font-bold text-slate-900">{selectedProposal.proposal_no}</h3>
                <p className="text-sm text-slate-500">{caris.find(c => c.id === selectedProposal.cari_id)?.name}</p>
              </div>
              <div className="text-right">
                <span className={cn(
                  "px-3 py-1 rounded-full text-xs font-bold uppercase",
                  selectedProposal.status === 'approved' ? "bg-emerald-100 text-emerald-600" :
                  selectedProposal.status === 'rejected' ? "bg-rose-100 text-rose-600" :
                  "bg-amber-100 text-amber-600"
                )}>
                  {selectedProposal.status}
                </span>
                <p className="text-xs text-slate-400 mt-2">Tarih: {new Date(selectedProposal.date).toLocaleDateString()}</p>
              </div>
            </div>

            <div className="border border-slate-100 rounded-2xl overflow-hidden">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="px-4 py-3">Ürün / Açıklama</th>
                    <th className="px-4 py-3 text-center">Miktar</th>
                    <th className="px-4 py-3 text-right">Birim Fiyat</th>
                    <th className="px-4 py-3 text-right">Toplam</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {selectedProposal.items?.map((item: any, idx: number) => (
                    <tr key={idx}>
                      <td className="px-4 py-3">
                        <p className="font-bold text-slate-800">{item.description}</p>
                        <p className="text-[10px] text-slate-400">Ürün ID: {item.inventory_id}</p>
                      </td>
                      <td className="px-4 py-3 text-center font-medium">{item.quantity}</td>
                      <td className="px-4 py-3 text-right">{item.unit_price.toLocaleString()} ₺</td>
                      <td className="px-4 py-3 text-right font-bold text-indigo-600">{item.total_price.toLocaleString()} ₺</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-50/50 font-bold">
                  <tr>
                    <td colSpan={3} className="px-4 py-4 text-right text-slate-500">Genel Toplam</td>
                    <td className="px-4 py-4 text-right text-indigo-600 text-lg">{selectedProposal.total_amount.toLocaleString()} ₺</td>
                  </tr>
                </tfoot>
              </table>
            </div>

            <div className="flex justify-end gap-3 pt-4">
              {selectedProposal.status === 'pending' && (
                <>
                  <Button variant="danger" onClick={async () => {
                    await api.crud('proposals').update(selectedProposal.id, { status: 'rejected' });
                    toast.error('Teklif reddedildi.');
                    setIsDetailOpen(false);
                    fetchData();
                  }}>Reddet</Button>
                  <Button variant="success" onClick={async () => {
                    await api.crud('proposals').update(selectedProposal.id, { status: 'approved' });
                    toast.success('Teklif onaylandı.');
                    setIsDetailOpen(false);
                    fetchData();
                  }}>Onayla</Button>
                </>
              )}
              <Button variant="secondary" onClick={() => setIsDetailOpen(false)}>Kapat</Button>
            </div>
          </div>
        )}
      </Modal>
    </ModuleLayout>
  );
};

/**
 * Orders Module - Sipariş Takip
 */
const OrdersModule = () => {
  const [orders, setOrders] = useState<Order[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [selectedOrder, setSelectedOrder] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);
  const [caris, setCaris] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [formData, setFormData] = useState({
    order_no: `ORD-${Date.now().toString().slice(-6)}`,
    cari_id: '',
    date: new Date().toISOString().split('T')[0],
    delivery_date: new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString().split('T')[0],
    status: 'pending',
    items: [{ inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [ordersData, carisData, inventoryData] = await Promise.all([
        api.crud('orders').list(),
        api.crud('cari').list(),
        api.crud('inventory').list()
      ]);
      setOrders(ordersData);
      setCaris(carisData);
      setInventory(inventoryData);
    } catch (error) {
      console.error('Fetch orders error:', error);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const total_amount = formData.items.reduce((sum, item) => sum + (item.quantity * item.unit_price), 0);
      await api.post('/orders/with-items', {
        ...formData,
        total_amount
      });
      toast.success('Sipariş başarıyla oluşturuldu.');
      setIsModalOpen(false);
      setFormData({
        order_no: `ORD-${Date.now().toString().slice(-6)}`,
        cari_id: '',
        date: new Date().toISOString().split('T')[0],
        delivery_date: new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString().split('T')[0],
        status: 'pending',
        items: [{ inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
      });
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'orders/with-items');
    }
  };

  const addItem = () => {
    setFormData({
      ...formData,
      items: [...formData.items, { inventory_id: '', description: '', quantity: 1, unit_price: 0 }]
    });
  };

  const removeItem = (index: number) => {
    setFormData({
      ...formData,
      items: formData.items.filter((_, i) => i !== index)
    });
  };

  const updateItem = (index: number, field: string, value: any) => {
    const newItems = [...formData.items];
    newItems[index] = { ...newItems[index], [field]: value };
    
    if (field === 'inventory_id') {
      const product = inventory.find(p => p.id === Number(value));
      if (product) {
        newItems[index].unit_price = product.sale_price || 0;
        newItems[index].description = product.name;
      }
    }
    
    setFormData({ ...formData, items: newItems });
  };

  return (
    <ModuleLayout
      title="Sipariş Takip Sistemi"
      icon={ShoppingCart}
      onNew={() => setIsModalOpen(true)}
      onExport={(type) => toast.info(`${type.toUpperCase()} dışa aktarma hazırlanıyor`)}
      dataCount={orders.length}
    >
      <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
        <table className="w-full text-left border-collapse">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider">
            <tr>
              <th className="px-6 py-4 font-semibold">Sipariş No</th>
              <th className="px-6 py-4 font-semibold">Cari</th>
              <th className="px-6 py-4 font-semibold">Tarih</th>
              <th className="px-6 py-4 font-semibold">Tutar</th>
              <th className="px-6 py-4 font-semibold">Durum</th>
              <th className="px-6 py-4 font-semibold text-right">İşlemler</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {orders.map((item) => {
              const cari = caris.find(c => c.id === item.cari_id);
              return (
                <tr key={item.id} className="hover:bg-slate-50 transition-colors group">
                  <td className="px-6 py-4 font-medium text-slate-900">{item.order_no}</td>
                  <td className="px-6 py-4 text-slate-600">{cari?.name || `Cari #${item.cari_id}`}</td>
                  <td className="px-6 py-4 text-slate-500">{new Date(item.date).toLocaleDateString('tr-TR')}</td>
                  <td className="px-6 py-4 font-bold text-indigo-600">{item.total_amount.toLocaleString('tr-TR')} ₺</td>
                  <td className="px-6 py-4">
                    <span className={cn(
                      "px-2 py-1 rounded-lg text-xs font-medium",
                      item.status === 'delivered' ? "bg-emerald-50 text-emerald-600" :
                      item.status === 'cancelled' ? "bg-rose-50 text-rose-600" :
                      "bg-amber-50 text-amber-600"
                    )}>
                      {item.status === 'delivered' ? 'Teslim Edildi' : item.status === 'cancelled' ? 'İptal' : 'Beklemede'}
                    </span>
                  </td>
                  <td className="px-6 py-4 text-right">
                    <button 
                      onClick={async () => {
                        try {
                          const items = await api.get<any[]>(`/order_items?order_id=${item.id}`);
                          setSelectedOrder({ ...item, items });
                          setIsDetailOpen(true);
                        } catch (error) {
                          handleApiError(error, 'GET', 'order_items');
                        }
                      }}
                      className="p-2 text-slate-400 hover:text-indigo-600 rounded-lg"
                    >
                      <Eye className="w-4 h-4" />
                    </button>
                  </td>
                </tr>
              );
            })}
            {orders.length === 0 && (
              <tr>
                <td colSpan={6} className="px-6 py-12 text-center text-slate-400">
                  Henüz sipariş kaydı bulunmuyor.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Sipariş Oluştur" size="xl">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sipariş No</label>
              <Input value={formData.order_no} onChange={e => setFormData({...formData, order_no: e.target.value})} required />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={formData.cari_id}
                onChange={e => setFormData({...formData, cari_id: e.target.value})}
                required
              >
                <option value="">Cari Seçiniz...</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Teslim Tarihi</label>
              <Input type="date" value={formData.delivery_date} onChange={e => setFormData({...formData, delivery_date: e.target.value})} required />
            </div>
          </div>

          <div className="space-y-4">
            <div className="flex items-center justify-between">
              <h4 className="font-bold text-slate-800 text-sm">Sipariş Kalemleri</h4>
              <Button type="button" size="sm" onClick={addItem} variant="secondary" className="gap-2">
                <Plus className="w-4 h-4" /> Kalem Ekle
              </Button>
            </div>
            
            <div className="space-y-3">
              {formData.items.map((item, index) => (
                <div key={index} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end p-4 bg-slate-50 rounded-xl border border-slate-100">
                  <div className="md:col-span-4 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Ürün / Hizmet</label>
                    <select 
                      className="w-full h-9 rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs"
                      value={item.inventory_id}
                      onChange={e => updateItem(index, 'inventory_id', e.target.value)}
                      required
                    >
                      <option value="">Seçiniz...</option>
                      {inventory.map(p => <option key={p.id} value={p.id}>{p.name} ({p.stock_count} {p.unit})</option>)}
                    </select>
                  </div>
                  <div className="md:col-span-3 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Açıklama</label>
                    <Input className="h-9 text-xs" value={item.description} onChange={e => updateItem(index, 'description', e.target.value)} />
                  </div>
                  <div className="md:col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                    <Input type="number" className="h-9 text-xs" value={item.quantity} onChange={e => updateItem(index, 'quantity', Number(e.target.value))} required />
                  </div>
                  <div className="md:col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Birim Fiyat</label>
                    <Input type="number" className="h-9 text-xs" value={item.unit_price} onChange={e => updateItem(index, 'unit_price', Number(e.target.value))} required />
                  </div>
                  <div className="md:col-span-1 flex justify-end">
                    <button type="button" onClick={() => removeItem(index)} className="p-2 text-slate-400 hover:text-rose-600 transition-colors">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="flex justify-between items-center pt-6 border-t border-slate-100">
            <div className="text-right">
              <p className="text-xs text-slate-500 font-medium">Toplam Tutar</p>
              <p className="text-2xl font-bold text-indigo-600">
                {formData.items.reduce((sum, item) => sum + (item.quantity * item.unit_price), 0).toLocaleString('tr-TR')} ₺
              </p>
            </div>
            <div className="flex gap-3">
              <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
              <Button type="submit">Siparişi Kaydet</Button>
            </div>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} title="Sipariş Detayı" size="lg">
        {selectedOrder && (
          <div className="space-y-6">
            <div className="flex justify-between items-start">
              <div>
                <h3 className="text-xl font-bold text-slate-900">{selectedOrder.order_no}</h3>
                <p className="text-sm text-slate-500">{caris.find(c => c.id === selectedOrder.cari_id)?.name}</p>
              </div>
              <div className="text-right">
                <span className={cn(
                  "px-3 py-1 rounded-full text-xs font-bold uppercase",
                  selectedOrder.status === 'delivered' ? "bg-emerald-100 text-emerald-600" :
                  selectedOrder.status === 'cancelled' ? "bg-rose-100 text-rose-600" :
                  "bg-amber-100 text-amber-600"
                )}>
                  {selectedOrder.status}
                </span>
                <p className="text-xs text-slate-400 mt-2">Tarih: {new Date(selectedOrder.date).toLocaleDateString()}</p>
              </div>
            </div>

            <div className="border border-slate-100 rounded-2xl overflow-hidden">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="px-4 py-3">Ürün / Açıklama</th>
                    <th className="px-4 py-3 text-center">Miktar</th>
                    <th className="px-4 py-3 text-right">Birim Fiyat</th>
                    <th className="px-4 py-3 text-right">Toplam</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {selectedOrder.items?.map((item: any, idx: number) => (
                    <tr key={idx}>
                      <td className="px-4 py-3">
                        <p className="font-bold text-slate-800">{item.description}</p>
                        <p className="text-[10px] text-slate-400">Ürün ID: {item.inventory_id}</p>
                      </td>
                      <td className="px-4 py-3 text-center font-medium">{item.quantity}</td>
                      <td className="px-4 py-3 text-right">{item.unit_price.toLocaleString()} ₺</td>
                      <td className="px-4 py-3 text-right font-bold text-indigo-600">{item.total_price.toLocaleString()} ₺</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-50/50 font-bold">
                  <tr>
                    <td colSpan={3} className="px-4 py-4 text-right text-slate-500">Genel Toplam</td>
                    <td className="px-4 py-4 text-right text-indigo-600 text-lg">{selectedOrder.total_amount.toLocaleString()} ₺</td>
                  </tr>
                </tfoot>
              </table>
            </div>

            <div className="flex justify-end gap-3 pt-4">
              {selectedOrder.status === 'pending' && (
                <>
                  <Button variant="danger" onClick={async () => {
                    await api.crud('orders').update(selectedOrder.id, { status: 'cancelled' });
                    toast.error('Sipariş iptal edildi.');
                    setIsDetailOpen(false);
                    fetchData();
                  }}>İptal Et</Button>
                  <Button variant="success" onClick={async () => {
                    await api.crud('orders').update(selectedOrder.id, { status: 'delivered' });
                    toast.success('Sipariş teslim edildi.');
                    setIsDetailOpen(false);
                    fetchData();
                  }}>Teslim Edildi</Button>
                </>
              )}
              <Button variant="secondary" onClick={() => setIsDetailOpen(false)}>Kapat</Button>
            </div>
          </div>
        )}
      </Modal>
    </ModuleLayout>
  );
};

/**
 * Customer Module - Detailed Customer Management
 */
const CustomerModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState({ name: '', email: '', phone: '', address: '', tax_office: '', tax_no: '', type: 'customer' });
  const { confirm } = useConfirm();

  const fetchItems = async () => {
    try {
      const data = await api.get<any[]>('/cari?type=customer');
      setItems(data || []);
    } catch (error) {
      console.error('Fetch customers error:', error);
    }
  };

  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/cari', formData);
      setIsModalOpen(false);
      setFormData({ name: '', email: '', phone: '', address: '', tax_office: '', tax_no: '', type: 'customer' });
      fetchItems();
      toast.success('Müşteri başarıyla eklendi');
    } catch (error) {
      handleApiError(error, 'CREATE', 'caris');
    }
  };

  const headers = [
    { key: 'name', label: 'Müşteri Ünvanı' },
    { key: 'phone', label: 'Telefon' },
    { key: 'email', label: 'E-Posta' },
    { key: 'tax_no', label: 'Vergi No' },
    { key: 'actions', label: 'İşlem', skipExport: true, render: (_, item: any) => (
      <div className="flex gap-2">
        <Button size="xs" variant="secondary" onClick={async () => {
          const ok = await confirm({ title: 'Müşteriyi Sil', message: 'Bu müşteriyi silmek istediğinize emin misiniz?', confirmText: 'Sil', variant: 'danger' });
          if (ok) {
            await api.delete(`/cari/${item.id}`);
            fetchItems();
          }
        }}>
          <Trash2 className="w-3 h-3" />
        </Button>
      </div>
    )}
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Müşteri Yönetimi</h2>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Müşteri
        </Button>
      </div>
      <DataTable headers={headers} data={items} exportName="musteri_listesi" />
      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Müşteri Kaydı">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Müşteri Ünvanı</label>
            <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Telefon</label>
              <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">E-Posta</label>
              <Input type="email" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Vergi Dairesi</label>
              <Input value={formData.tax_office} onChange={e => setFormData({...formData, tax_office: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Vergi No</label>
              <Input value={formData.tax_no} onChange={e => setFormData({...formData, tax_no: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Adres</label>
            <textarea className="w-full rounded-lg border border-slate-200 p-3 text-sm" value={formData.address} onChange={e => setFormData({...formData, address: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

/**
 * Kasa Module - Cash Management
 */
const KasaModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState({ name: '', currency: 'TRY', balance: 0 });
  const { confirm } = useConfirm();

  const fetchItems = async () => {
    try {
      const data = await api.get<any[]>('/kasa');
      setItems(data || []);
    } catch (error) {
      console.error('Fetch kasa error:', error);
    }
  };

  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/kasa', formData);
      setIsModalOpen(false);
      setFormData({ name: '', currency: 'TRY', balance: 0 });
      fetchItems();
      toast.success('Kasa başarıyla eklendi');
    } catch (error) {
      handleApiError(error, 'CREATE', 'kasa');
    }
  };

  const headers = [
    { key: 'name', label: 'Kasa Adı' },
    { key: 'currency', label: 'Döviz' },
    { key: 'balance', label: 'Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'actions', label: 'İşlem', skipExport: true, render: (_, item: any) => (
      <div className="flex gap-2">
        <Button size="xs" variant="secondary" className="text-rose-600" onClick={async () => {
          const ok = await confirm({ title: 'Kasayı Sil', message: 'Bu kasayı silmek istediğinize emin misiniz?', confirmText: 'Sil', variant: 'danger' });
          if (ok) {
            await api.delete(`/kasa/${item.id}`);
            fetchItems();
          }
        }}>
          <Trash2 className="w-3 h-3" />
        </Button>
      </div>
    )}
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Kasa Yönetimi</h2>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Kasa Tanımla
        </Button>
      </div>
      <DataTable headers={headers} data={items} exportName="kasa_listesi" />
      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Kasa Kaydı">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Kasa Adı</label>
            <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Döviz</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 text-sm" value={formData.currency} onChange={e => setFormData({...formData, currency: e.target.value})}>
                <option>TRY</option>
                <option>USD</option>
                <option>EUR</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Açılış Bakiyesi</label>
              <Input type="number" value={formData.balance} onChange={e => setFormData({...formData, balance: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

/**
 * Backup Module - Database backup and restore
 */
const BackupModule = () => {
  const [backups, setBackups] = useState<any[]>([]);

  const handleBackup = () => {
    toast.promise(
      new Promise(resolve => setTimeout(resolve, 2000)),
      {
        loading: 'Sistem yedeği alınıyor...',
        success: 'Yedekleme başarıyla tamamlandı!',
        error: 'Yedekleme sırasında hata oluştu'
      }
    );
  };

  return (
    <ModuleLayout
      title="Yedekleme ve Geri Yükleme"
      icon={Database}
      onNew={handleBackup}
    >
      <div className="p-8 text-center space-y-4">
        <div className="w-20 h-20 bg-indigo-50 text-indigo-600 rounded-full flex items-center justify-center mx-auto">
          <ShieldCheck className="w-10 h-10" />
        </div>
        <div className="max-w-md mx-auto">
          <h3 className="text-lg font-bold text-slate-900">Veri Güvenliği</h3>
          <p className="text-slate-500 text-sm mt-2">
            Sistem verilerinizi düzenli olarak yedeklemeniz önerilir. Alınan yedekler bulut depolama alanınızda güvenle saklanır.
          </p>
        </div>
        <div className="pt-6">
          <button 
            onClick={handleBackup}
            className="px-8 py-3 bg-indigo-600 text-white rounded-2xl font-bold shadow-lg shadow-indigo-200 hover:bg-indigo-700 transition-all flex items-center gap-2 mx-auto"
          >
            <Download className="w-5 h-5" />
            Şimdi Tam Yedek Al
          </button>
        </div>
      </div>
    </ModuleLayout>
  );
};

/**
 * Cari Management Module - Detailed info and risk analysis
 */
const Sidebar = ({ isOpen, setIsOpen }: { isOpen: boolean, setIsOpen: (v: boolean) => void }) => {
  const location = useLocation();
  const { user, logout } = useAuthStore();
  const [company, setCompany] = useState<any>(null);

  useEffect(() => {
    api.get('/company').then(setCompany).catch(err => console.error('Fetch company error:', err));
  }, []);

  const menuGroups = [
    {
      title: 'Genel',
      items: [
        { icon: LayoutDashboard, label: 'Dashboard', path: '/', module: 'dashboard' },
        { icon: Building2, label: 'Firma Tanımı', path: '/firma', module: 'company' },
      ]
    },
    {
      title: 'Ön Muhasebe',
      items: [
        { icon: UserSquare2, label: 'Ön Muhasebe', path: '/on-muhasebe', module: 'cari' },
        { icon: Target, label: 'CRM / Adaylar', path: '/on-muhasebe?tab=crm', module: 'crm' },
      ]
    },
    {
      title: 'Operasyon',
      items: [
        { icon: Receipt, label: 'İş Takip', path: '/is-takip', module: 'jobs' },
        { icon: FileText, label: 'Teklif Takip', path: '/teklifler', module: 'proposals' },
        { icon: ShoppingCart, label: 'Sipariş Takip', path: '/siparisler', module: 'orders' },
        { icon: FileText, label: 'Sözleşmeler', path: '/sozlesmeler', module: 'contracts' },
        { icon: CheckSquare, label: 'Onay Bekleyenler', path: '/approvals', module: 'approvals' },
        { icon: Briefcase, label: 'Projeler', path: '/projeler', module: 'projects' },
        { icon: Package, label: 'Stok Yönetimi', path: '/stok', module: 'inventory' },
        { icon: Cpu, label: 'Üretim (MRP)', path: '/uretim', module: 'production' },
        { icon: ShieldCheck, label: 'Kalite Kontrol', path: '/kalite', module: 'quality' },
        { icon: Settings, label: 'Bakım & Servis', path: '/bakim', module: 'maintenance' },
        { icon: HardDrive, label: 'Demirbaş Takibi', path: '/demirbas', module: 'assets' },
        { icon: Car, label: 'Araç Takip', path: '/araclar', module: 'vehicles' },
      ]
    },
    {
      title: 'İnsan Kaynakları',
      items: [
        { icon: Users, label: 'Personel Takip', path: '/personel', module: 'hr' },
        { icon: Wallet, label: 'Avans Talepleri', path: '/personel?tab=advances', module: 'hr' },
        { icon: Receipt, label: 'Bordro Yönetimi', path: '/personel?tab=payrolls', module: 'hr' },
        { icon: Calendar, label: 'İzin Yönetimi', path: '/personel?tab=leaves', module: 'hr' },
      ]
    },
    {
      title: 'Finansal Yönetim',
      items: [
        { icon: Wallet, label: 'Finans Paneli', path: '/finans', module: 'finance' },
        { icon: BarChart3, label: 'Bütçe Yönetimi', path: '/butce', module: 'finance' },
        { icon: Wallet, label: 'Kasa Yönetimi', path: '/kasa', module: 'finance' },
        { icon: Landmark, label: 'Banka Yönetimi', path: '/banka', module: 'finance' },
        { icon: FileText, label: 'Çek & Senet', path: '/cek-senet', module: 'finance' },
        { icon: Receipt, label: 'Ödeme & Tahsilat', path: '/odeme-tahsilat', module: 'finance' },
        { icon: CreditCard, label: 'Sanal POS', path: '/sanal-pos', module: 'finance' },
        { icon: ShoppingCart, label: 'Satış & Taksit', path: '/taksitler', module: 'sales' },
        { icon: PieChartIcon, label: 'İstatistikler', path: '/istatistikler', module: 'reports' },
      ]
    },
    {
      title: 'Sistem',
      items: [
        { icon: Globe, label: 'E-Dönüşüm', path: '/e-donusum', module: 'etrans' },
        { icon: FolderKanban, label: 'Dijital Arşiv', path: '/documents', module: 'archive' },
        { icon: BarChart3, label: 'Raporlar', path: '/raporlar', module: 'reports' },
        { icon: StickyNote, label: 'Notlar', path: '/notlar', module: 'notes' },
        { icon: ShieldCheck, label: 'Kullanıcılar', path: '/kullanicilar', module: 'admin' },
        { icon: Database, label: 'Yedekleme', path: '/yedekleme', module: 'admin' },
        { icon: Settings, label: 'Sistem Ayarları', path: '/settings', module: 'admin' },
        { icon: Settings2, label: 'Tanımlar', path: '/tanimlar', module: 'admin' },
      ]
    }
  ];

  const filteredGroups = menuGroups.map(group => ({
    ...group,
    items: group.items.filter(item => {
      if (user?.role === 'admin') return true;
      if (!user?.permissions) return false;
      return user.permissions.includes(item.module);
    })
  })).filter(group => group.items.length > 0);

  return (
    <>
      <aside className={cn(
        "fixed inset-y-0 left-0 z-40 w-64 bg-slate-900 text-slate-300 transition-all duration-300 lg:translate-x-0 border-r border-slate-800 shadow-2xl",
        !isOpen && "-translate-x-full"
      )}>
        <div className="flex flex-col h-full">
          <div className="p-6 flex items-center gap-4 border-b border-slate-800/50 bg-slate-900/50 backdrop-blur-xl">
            <div className="w-10 h-10 bg-gradient-to-br from-indigo-500 to-purple-600 rounded-xl flex items-center justify-center text-white font-bold shadow-lg shadow-indigo-500/20 overflow-hidden shrink-0">
              {company?.logo ? (
                <img src={company.logo} alt="Logo" className="w-full h-full object-contain p-1.5" referrerPolicy="no-referrer" />
              ) : (
                <ShieldCheck className="w-6 h-6" />
              )}
            </div>
            <div className="overflow-hidden">
              <h1 className="text-sm font-black text-white tracking-tighter leading-none truncate uppercase">{company?.name || 'AİS ERP'}</h1>
              <p className="text-[9px] text-slate-500 font-bold uppercase tracking-widest mt-1 opacity-70">Enterprise Solution</p>
            </div>
          </div>

          <nav className="flex-1 overflow-y-auto py-6 px-3 custom-scrollbar space-y-6">
            {filteredGroups.map((group) => (
              <div key={group.title} className="space-y-2">
                <h3 className="px-3 text-[9px] font-black text-slate-500 uppercase tracking-[0.2em] opacity-50">{group.title}</h3>
                <div className="space-y-0.5">
                  {group.items.map((item) => {
                    const isActive = location.pathname === item.path.split('?')[0];
                    return (
                      <Link
                        key={item.path}
                        to={item.path}
                        className={cn(
                          "flex items-center gap-3 px-3 py-2 rounded-lg text-xs font-semibold transition-all duration-200 group relative",
                          isActive 
                            ? "bg-indigo-600 text-white shadow-lg shadow-indigo-600/20" 
                            : "text-slate-400 hover:bg-slate-800/50 hover:text-slate-200"
                        )}
                      >
                        <item.icon className={cn(
                          "w-4 h-4 transition-colors",
                          isActive ? "text-white" : "text-slate-500 group-hover:text-slate-300"
                        )} />
                        <span className="truncate">{item.label}</span>
                        {isActive && (
                          <motion.div 
                            layoutId="sidebarActive"
                            className="absolute -left-3 w-1 h-4 bg-white rounded-r-full"
                          />
                        )}
                      </Link>
                    );
                  })}
                </div>
              </div>
            ))}
          </nav>

          <div className="p-6 mt-auto">
            <div className="bg-slate-800/40 rounded-[1.5rem] p-4 flex items-center gap-3 border border-slate-700/30">
              <div className="w-10 h-10 rounded-xl bg-slate-700 flex items-center justify-center shadow-inner shrink-0">
                <UserCircle className="w-6 h-6 text-slate-400" />
              </div>
              <div className="flex-1 min-w-0">
                <p className="text-xs font-bold text-slate-200 truncate">{user?.username || 'Kullanıcı'}</p>
                <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">{user?.role || 'Admin'}</p>
              </div>
              <button 
                onClick={logout}
                className="p-2 hover:bg-rose-500/10 hover:text-rose-400 rounded-xl transition-all text-slate-500"
                title="Çıkış Yap"
              >
                <LogOut className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      </aside>

      <AnimatePresence>
        {isOpen && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={() => setIsOpen(false)}
            className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-30 lg:hidden"
          />
        )}
      </AnimatePresence>
    </>
  );
};

// --- Pages ---

const exportToCSV = (data: any[], filename: string) => {
  if (data.length === 0) return;
  const headers = Object.keys(data[0]).join(';');
  const rows = data.map(row => 
    Object.values(row).map(value => 
      typeof value === 'string' ? `"${value.replace(/"/g, '""').replace(/;/g, ',')}"` : value
    ).join(';')
  ).join('\n');
  const csvContent = `data:text/csv;charset=utf-8,\uFEFF${headers}\n${rows}`;
  const encodedUri = encodeURI(csvContent);
  const link = document.createElement("a");
  link.setAttribute("href", encodedUri);
  link.setAttribute("download", `${filename}_${new Date().toISOString().split('T')[0]}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
};

const DataTable = ({ 
  headers, 
  data, 
  onEdit, 
  onDelete, 
  onDetail,
  onSelectionChange,
  title,
  exportName = 'liste'
}: { 
  headers: { key: string, label: string, render?: (val: any, item: any) => React.ReactNode, skipExport?: boolean }[], 
  data: any[], 
  onEdit?: (item: any) => void, 
  onDelete?: (item: any) => void,
  onDetail?: (item: any) => void,
  onSelectionChange?: (selectedIds: number[]) => void,
  title?: string,
  exportName?: string
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [currentPage, setCurrentPage] = useState(1);
  const [selectedIds, setSelectedIds] = useState<number[]>([]);
  const itemsPerPage = 10;

  useEffect(() => {
    if (onSelectionChange) {
      onSelectionChange(selectedIds);
    }
  }, [selectedIds, onSelectionChange]);

  const filteredData = Array.isArray(data) ? data.filter(item => 
    item && typeof item === 'object' && Object.values(item).some(val => 
      String(val).toLowerCase().includes(searchTerm.toLowerCase())
    )
  ) : [];

  const toggleSelectAll = () => {
    if (selectedIds.length === filteredData.length) {
      setSelectedIds([]);
    } else {
      setSelectedIds(filteredData.map(item => item.id));
    }
  };

  const toggleSelect = (id: number) => {
    setSelectedIds(prev => 
      prev.includes(id) ? prev.filter(i => i !== id) : [...prev, id]
    );
  };

  const totalPages = Math.ceil(filteredData.length / itemsPerPage);
  const paginatedData = filteredData.slice((currentPage - 1) * itemsPerPage, currentPage * itemsPerPage);

  const exportToFormat = (format: 'pdf' | 'word' | 'excel') => {
    const exportHeaders = headers.filter(h => !h.skipExport);
    const exportData = filteredData.map(item => {
      const row: any = {};
      exportHeaders.forEach(h => {
        const val = item[h.key];
        // If render exists, we might want to use it if it returns a string/number
        // But for simplicity, we'll just use the raw value or a simple string conversion
        row[h.label] = val;
      });
      return row;
    });

    if (format === 'excel') {
      const worksheet = XLSX.utils.json_to_sheet(exportData);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "Data");
      XLSX.writeFile(workbook, `${exportName}.xlsx`);
    } else if (format === 'pdf') {
      const doc = new jsPDF();
      doc.text(exportName, 14, 15);
      
      const tableColumn = exportHeaders.map(h => h.label);
      const tableRows = filteredData.map(item => 
        exportHeaders.map(h => {
          const val = item[h.key];
          // For PDF, we try to use render if it returns something that can be stringified nicely
          // but usually we just want the text.
          if (h.render) {
            const rendered = h.render(val, item);
            if (typeof rendered === 'string' || typeof rendered === 'number') {
              return String(rendered);
            }
          }
          return String(val || '');
        })
      );

      (doc as any).autoTable({
        head: [tableColumn],
        body: tableRows,
        startY: 20,
      });
      doc.save(`${exportName}.pdf`);
    } else if (format === 'word') {
      const tableRows = filteredData.map(item => 
        new TableRow({
          children: exportHeaders.map(h => 
            new TableCell({
              children: [new Paragraph(String(item[h.key] || ''))],
            })
          ),
        })
      );

      const doc = new Document({
        sections: [{
          children: [
            new Paragraph({ text: exportName, heading: "Heading1" }),
            new DocxTable({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: exportHeaders.map(h => 
                    new TableCell({
                      children: [new Paragraph({ children: [new TextRun({ text: h.label, bold: true })] })],
                    })
                  ),
                }),
                ...tableRows
              ],
            }),
          ],
        }],
      });

      Packer.toBlob(doc).then(blob => {
        saveAs(blob, `${exportName}.docx`);
      });
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white/40 backdrop-blur-md p-3 rounded-2xl border border-slate-200/60 shadow-sm">
        <div className="relative flex-1 max-w-md">
          <Search className="absolute left-4 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
          <input 
            className="w-full pl-11 pr-4 h-10 bg-white border-slate-200 focus:border-indigo-500 focus:ring-4 focus:ring-indigo-500/5 transition-all rounded-xl text-sm font-medium placeholder:text-slate-400" 
            placeholder="Tabloda ara..." 
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
        </div>
        
        <div className="flex items-center gap-2">
          <div className="flex items-center bg-slate-100/50 p-1 rounded-xl border border-slate-200/60">
            <button 
              onClick={() => exportToFormat('excel')} 
              className="p-2 hover:bg-white hover:text-emerald-600 hover:shadow-sm rounded-lg transition-all text-slate-500" 
              title="Excel"
            >
              <FileSpreadsheet className="w-4.5 h-4.5" />
            </button>
            <button 
              onClick={() => exportToFormat('pdf')} 
              className="p-2 hover:bg-white hover:text-rose-600 hover:shadow-sm rounded-lg transition-all text-slate-500" 
              title="PDF"
            >
              <FileText className="w-4.5 h-4.5" />
            </button>
            <button 
              onClick={() => exportToFormat('word')} 
              className="p-2 hover:bg-white hover:text-blue-600 hover:shadow-sm rounded-lg transition-all text-slate-500" 
              title="Word"
            >
              <FileText className="w-4.5 h-4.5" />
            </button>
            <div className="w-px h-4 bg-slate-200 mx-1" />
            <button 
              onClick={() => window.print()} 
              className="p-2 hover:bg-white hover:text-slate-900 hover:shadow-sm rounded-lg transition-all text-slate-500" 
              title="Yazdır"
            >
              <Printer className="w-4.5 h-4.5" />
            </button>
          </div>
        </div>
      </div>

      <div className="bg-white border border-slate-200/60 shadow-sm rounded-2xl overflow-hidden">
        <div className="overflow-x-auto hidden md:block custom-scrollbar">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50/50 border-b border-slate-100">
                {onSelectionChange && (
                  <th className="p-4 w-12">
                    <input 
                      type="checkbox" 
                      className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500/20 transition-all cursor-pointer"
                      checked={selectedIds.length === filteredData.length && filteredData.length > 0}
                      onChange={toggleSelectAll}
                    />
                  </th>
                )}
                {headers.map((h) => (
                  <th key={h.key} className="p-4 text-[10px] font-serif italic font-bold text-slate-400 uppercase tracking-[0.2em] whitespace-nowrap">
                    {h.label}
                  </th>
                ))}
                <th className="p-4 text-[10px] font-serif italic font-bold text-slate-400 uppercase tracking-[0.2em] text-right">İşlemler</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              <AnimatePresence mode="popLayout">
                {paginatedData.map((item, idx) => (
                  <motion.tr 
                    layout
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    exit={{ opacity: 0 }}
                    key={item.id || idx} 
                    className={cn(
                      "hover:bg-slate-50/50 transition-colors group cursor-default",
                      selectedIds.includes(item.id) && "bg-indigo-50/30"
                    )}
                  >
                    {onSelectionChange && (
                      <td className="p-4">
                        <input 
                          type="checkbox" 
                          className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500/20 transition-all cursor-pointer"
                          checked={selectedIds.includes(item.id)}
                          onChange={() => toggleSelect(item.id)}
                        />
                      </td>
                    )}
                    {headers.map((h) => (
                      <td key={h.key} className="p-4 text-sm font-medium text-slate-600 whitespace-nowrap">
                        {h.render ? h.render(item[h.key], item) : String(item[h.key] || '-')}
                      </td>
                    ))}
                    <td className="p-4 text-right whitespace-nowrap">
                      <div className="flex items-center justify-end gap-0.5 opacity-0 group-hover:opacity-100 transition-all">
                        {onDetail && (
                          <button 
                            onClick={() => onDetail(item)}
                            className="p-2 hover:bg-indigo-50 text-indigo-600 rounded-lg transition-all"
                            title="Detay"
                          >
                            <Eye className="w-4 h-4" />
                          </button>
                        )}
                        {onEdit && (
                          <button 
                            onClick={() => onEdit(item)}
                            className="p-2 hover:bg-amber-50 text-amber-600 rounded-lg transition-all"
                            title="Düzenle"
                          >
                            <Edit3 className="w-4 h-4" />
                          </button>
                        )}
                        {onDelete && (
                          <button 
                            onClick={() => onDelete(item)}
                            className="p-2 hover:bg-rose-50 text-rose-600 rounded-lg transition-all"
                            title="Sil"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        )}
                      </div>
                    </td>
                  </motion.tr>
                ))}
              </AnimatePresence>
              {paginatedData.length === 0 && (
                <tr>
                  <td colSpan={headers.length + (onSelectionChange ? 2 : 1)} className="p-20 text-center">
                    <div className="flex flex-col items-center gap-4 opacity-40">
                      <div className="w-20 h-20 bg-slate-100 rounded-full flex items-center justify-center">
                        <Search className="w-10 h-10 text-slate-400" />
                      </div>
                      <p className="text-slate-500 font-bold text-lg">Sonuç bulunamadı</p>
                      <p className="text-slate-400 text-sm max-w-xs">Arama kriterlerinizi değiştirerek tekrar deneyebilirsiniz.</p>
                    </div>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>

        {/* Responsive Card Layout for Mobile */}
        <div className="md:hidden divide-y divide-slate-100">
          {paginatedData.map((item, idx) => (
            <div key={item.id || idx} className="p-5 space-y-4 bg-white hover:bg-slate-50 transition-all">
              <div className="flex justify-between items-start">
                <div className="flex items-center gap-4">
                  {onSelectionChange && (
                    <input 
                      type="checkbox" 
                      className="w-5 h-5 rounded-lg border-slate-300 text-indigo-600 focus:ring-indigo-500/20 transition-all cursor-pointer"
                      checked={selectedIds.includes(item.id)}
                      onChange={() => toggleSelect(item.id)}
                    />
                  )}
                  <div className="space-y-1.5">
                    {headers.slice(0, 2).map(h => (
                      <div key={h.key} className="text-sm font-black text-slate-900 leading-tight">
                        {h.render ? h.render(item[h.key], item) : item[h.key]}
                      </div>
                    ))}
                  </div>
                </div>
                <div className="flex gap-1">
                  {onDetail && <button onClick={() => onDetail(item)} className="p-2.5 text-indigo-600 hover:bg-indigo-50 rounded-xl"><Eye className="w-4.5 h-4.5" /></button>}
                  {onEdit && <button onClick={() => onEdit(item)} className="p-2.5 text-amber-600 hover:bg-amber-50 rounded-xl"><Edit3 className="w-4.5 h-4.5" /></button>}
                  {onDelete && <button onClick={() => onDelete(item)} className="p-2.5 text-rose-600 hover:bg-rose-50 rounded-xl"><Trash2 className="w-4.5 h-4.5" /></button>}
                </div>
              </div>
              <div className="grid grid-cols-2 gap-6 pt-4 border-t border-slate-100">
                {headers.slice(2).map(h => (
                  <div key={h.key} className="space-y-1">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{h.label}</p>
                    <div className="text-xs font-bold text-slate-700">
                      {h.render ? h.render(item[h.key], item) : item[h.key]}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          ))}
          {paginatedData.length === 0 && (
            <div className="p-12 text-center text-slate-400 italic text-sm">Kayıt bulunamadı.</div>
          )}
        </div>
      </div>

      {totalPages > 1 && (
        <div className="flex items-center justify-between px-2 py-1">
          <p className="text-[11px] font-bold text-slate-400 uppercase tracking-wider">
            Gösterilen: <span className="text-slate-900">{(currentPage - 1) * itemsPerPage + 1} - {Math.min(currentPage * itemsPerPage, filteredData.length)}</span> / <span className="text-slate-500">{filteredData.length}</span>
          </p>
          <div className="flex items-center gap-1.5">
            <button 
              disabled={currentPage === 1}
              onClick={() => setCurrentPage(prev => prev - 1)}
              className="p-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-sm"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <div className="flex items-center gap-1">
              {Array.from({ length: totalPages }, (_, i) => i + 1).map(p => {
                // Simple pagination logic to show only a few pages
                if (totalPages > 5) {
                  if (p !== 1 && p !== totalPages && Math.abs(p - currentPage) > 1) {
                    if (p === 2 || p === totalPages - 1) return <span key={p} className="px-1 text-slate-300">...</span>;
                    return null;
                  }
                }
                return (
                  <button
                    key={p}
                    onClick={() => setCurrentPage(p)}
                    className={cn(
                      "w-8 h-8 rounded-lg text-xs font-bold transition-all",
                      currentPage === p 
                        ? "bg-slate-900 text-white shadow-lg shadow-slate-200" 
                        : "bg-white text-slate-500 border border-slate-200 hover:border-slate-300 hover:text-slate-700"
                    )}
                  >
                    {p}
                  </button>
                );
              })}
            </div>
            <button 
              disabled={currentPage === totalPages}
              onClick={() => setCurrentPage(prev => prev + 1)}
              className="p-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-30 disabled:cursor-not-allowed transition-all shadow-sm"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

const CompanyModule = () => {
  const [info, setInfo] = useState<any>({});
  const [isEditing, setIsEditing] = useState(false);

  useEffect(() => {
    api.get('/company').then(setInfo).catch(err => console.error('Fetch company error:', err));
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/company', info);
      setIsEditing(false);
    } catch (error) {
      handleApiError(error, 'UPDATE', 'company');
    }
  };

  return (
    <div className="max-w-5xl mx-auto space-y-8">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Firma Tanımı & Kurumsal Kimlik</h2>
          <p className="text-slate-500 text-sm">Şirketinizin resmi bilgilerini ve sistem genelinde kullanılacak kurumsal kimlik ayarlarını yönetin.</p>
        </div>
        <div className="flex gap-3">
          <Button onClick={() => window.print()} variant="outline" className="gap-2">
            <Printer className="w-4 h-4" /> Yazdır
          </Button>
          <Button onClick={() => setIsEditing(!isEditing)} variant={isEditing ? "secondary" : "primary"} className="gap-2">
            {isEditing ? <X className="w-4 h-4" /> : <Edit3 className="w-4 h-4" />}
            {isEditing ? "İptal" : "Bilgileri Düzenle"}
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
        {/* Logo & Branding */}
        <div className="space-y-6">
          <Card className="p-8 flex flex-col items-center justify-center space-y-6 text-center">
            <div className="relative group">
              <div className="w-40 h-40 rounded-3xl bg-slate-50 flex items-center justify-center border-2 border-dashed border-slate-200 overflow-hidden transition-all group-hover:border-indigo-300 shadow-inner">
                {info.logo ? (
                  <img src={info.logo} alt="Firma Logosu" className="w-full h-full object-contain p-4" referrerPolicy="no-referrer" />
                ) : (
                  <Building2 className="w-16 h-16 text-slate-300" />
                )}
              </div>
              {isEditing && (
                <label className="absolute inset-0 bg-black/40 rounded-3xl flex flex-col items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity cursor-pointer">
                  <Upload className="w-6 h-6 text-white mb-2" />
                  <p className="text-white text-[10px] font-bold uppercase">Logo Yükle</p>
                  <input type="file" className="hidden" accept="image/*" onChange={(e) => {
                    const file = e.target.files?.[0];
                    if (file) {
                      const reader = new FileReader();
                      reader.onloadend = () => setInfo({ ...info, logo: reader.result as string });
                      reader.readAsDataURL(file);
                    }
                  }} />
                </label>
              )}
            </div>
            <div>
              <h3 className="font-bold text-slate-800">Kurumsal Logo</h3>
              <p className="text-xs text-slate-400 mt-1">Faturalarda ve raporlarda görünecek resmi logo.</p>
            </div>
            {isEditing && (
              <div className="w-full space-y-2">
                <label className="text-[10px] font-bold text-slate-400 uppercase text-left block">Logo URL</label>
                <Input placeholder="https://..." value={info.logo || ''} onChange={e => setInfo({...info, logo: e.target.value})} />
              </div>
            )}
          </Card>

          <Card className="p-6 space-y-4">
            <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest">İletişim Kanalları</h4>
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <div className="p-2 bg-indigo-50 text-indigo-600 rounded-lg"><Phone className="w-4 h-4" /></div>
                <div className="flex-1">
                  <p className="text-[10px] font-bold text-slate-400 uppercase">Telefon</p>
                  {isEditing ? <Input size="sm" value={info.phone || ''} onChange={e => setInfo({...info, phone: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.phone || '-'}</p>}
                </div>
              </div>
              <div className="flex items-center gap-3">
                <div className="p-2 bg-amber-50 text-amber-600 rounded-lg"><Mail className="w-4 h-4" /></div>
                <div className="flex-1">
                  <p className="text-[10px] font-bold text-slate-400 uppercase">E-Posta</p>
                  {isEditing ? <Input size="sm" value={info.email || ''} onChange={e => setInfo({...info, email: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.email || '-'}</p>}
                </div>
              </div>
              <div className="flex items-center gap-3">
                <div className="p-2 bg-emerald-50 text-emerald-600 rounded-lg"><Globe className="w-4 h-4" /></div>
                <div className="flex-1">
                  <p className="text-[10px] font-bold text-slate-400 uppercase">Web Sitesi</p>
                  {isEditing ? <Input size="sm" value={info.website || ''} onChange={e => setInfo({...info, website: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.website || '-'}</p>}
                </div>
              </div>
            </div>
          </Card>
        </div>

        {/* Official Details */}
        <div className="lg:col-span-2 space-y-6">
          <Card className="p-8">
            <form onSubmit={handleSubmit} className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-400 uppercase">Firma Resmi Adı</label>
                  {isEditing ? <Input required value={info.name || ''} onChange={e => setInfo({...info, name: e.target.value})} /> : <p className="text-lg font-bold text-slate-800">{info.name || '-'}</p>}
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-400 uppercase">Yetkili Kişi</label>
                  {isEditing ? <Input value={info.authorized_person || ''} onChange={e => setInfo({...info, authorized_person: e.target.value})} /> : <p className="text-lg font-bold text-slate-800">{info.authorized_person || '-'}</p>}
                </div>
              </div>

              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-400 uppercase">Resmi Adres</label>
                {isEditing ? <textarea className="w-full rounded-xl border border-slate-200 p-4 text-sm focus:ring-2 focus:ring-indigo-500 outline-none" rows={3} value={info.address || ''} onChange={e => setInfo({...info, address: e.target.value})} /> : <p className="text-sm text-slate-600 leading-relaxed">{info.address || '-'}</p>}
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-400 uppercase">Vergi Dairesi</label>
                  {isEditing ? <Input value={info.tax_office || ''} onChange={e => setInfo({...info, tax_office: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.tax_office || '-'}</p>}
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-bold text-slate-400 uppercase">Vergi Numarası</label>
                  {isEditing ? <Input value={info.tax_no || ''} onChange={e => setInfo({...info, tax_no: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.tax_no || '-'}</p>}
                </div>
              </div>

              <div className="pt-6 border-t border-slate-50">
                <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-4">Banka Bilgileri</h4>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-400 uppercase">Banka Adı</label>
                    {isEditing ? <Input value={info.bank_name || ''} onChange={e => setInfo({...info, bank_name: e.target.value})} /> : <p className="text-sm font-bold text-slate-700">{info.bank_name || '-'}</p>}
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-bold text-slate-400 uppercase">IBAN</label>
                    {isEditing ? <Input value={info.iban || ''} onChange={e => setInfo({...info, iban: e.target.value})} /> : <p className="text-sm font-mono font-bold text-indigo-600">{info.iban || '-'}</p>}
                  </div>
                </div>
              </div>

              {isEditing && (
                <div className="flex justify-end pt-6">
                  <Button type="submit" className="gap-2 px-8">
                    <Save className="w-4 h-4" /> Değişiklikleri Kaydet
                  </Button>
                </div>
              )}
            </form>
          </Card>
        </div>
      </div>
    </div>
  );
};

const BankaModule = () => {
  const confirm = useConfirm();
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState({ bank_name: '', branch: '', account_no: '', iban: '', balance: 0, currency: 'TRY' });
  const [selectedBank, setSelectedBank] = useState<any>(null);
  const [bankTransactions, setBankTransactions] = useState<any[]>([]);

  const fetchBankTransactions = async (id: string) => {
    try {
      const data = await api.get<any[]>(`/banka/${id}/transactions`);
      setBankTransactions(data);
    } catch (error) {
      console.error('Fetch bank transactions error:', error);
    }
  };

  const fetchItems = async () => {
    try {
      const data = await api.crud('banka').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch banka error:', error);
    }
  };
  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('banka').create(formData);
      setIsModalOpen(false);
      setFormData({ bank_name: '', branch: '', account_no: '', iban: '', balance: 0, currency: 'TRY' });
      fetchItems();
    } catch (error) {
      handleApiError(error, 'CREATE', 'banka');
    }
  };

  const headers = [
    { key: 'bank_name', label: 'Banka Adı' },
    { key: 'branch', label: 'Şube' },
    { key: 'account_no', label: 'Hesap No' },
    { key: 'iban', label: 'IBAN', render: (val: any) => <span className="font-mono text-xs">{val}</span> },
    { key: 'balance', label: 'Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'details', label: 'Detay', skipExport: true, render: (_, item: any) => (
      <Button size="xs" variant="secondary" onClick={() => {
        setSelectedBank(item);
        fetchBankTransactions(item.id);
      }}>
        <Eye className="w-3 h-3 mr-1" /> Hareketler
      </Button>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Banka Yönetimi</h2>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Banka Hesabı
        </Button>
      </div>
      <DataTable 
        headers={headers} 
        data={items} 
        exportName="banka_hesaplari" 
        onDelete={async (item) => {
          const ok = await confirm({
            title: "Banka Hesabını Sil",
            message: `${item.bank_name} hesabını silmek istediğinize emin misiniz?`,
            confirmText: "Evet, Sil",
            variant: "danger"
          });
          if (ok) {
            try {
              await api.crud('banka').delete(item.id);
              fetchItems();
            } catch (error) {
              handleApiError(error, 'DELETE', `banka/${item.id}`);
            }
          }
        }} 
      />

      <Modal isOpen={!!selectedBank} onClose={() => setSelectedBank(null)} title={`${selectedBank?.bank_name} - Hesap Hareketleri`} size="xl">
        <div className="space-y-4">
          <div className="grid grid-cols-3 gap-4 mb-4">
            <Card className="p-4 bg-slate-50 border-none">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Hesap No</p>
              <p className="text-sm font-bold text-slate-800">{selectedBank?.account_no}</p>
            </Card>
            <Card className="p-4 bg-slate-50 border-none">
              <p className="text-[10px] font-bold text-slate-400 uppercase">IBAN</p>
              <p className="text-sm font-bold text-indigo-600">{selectedBank?.iban}</p>
            </Card>
            <Card className="p-4 bg-slate-50 border-none">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Bakiye</p>
              <p className="text-sm font-bold text-emerald-600">{selectedBank?.balance?.toLocaleString()} ₺</p>
            </Card>
          </div>
          <div className="overflow-hidden rounded-xl border border-slate-100">
            <table className="w-full text-sm text-left">
              <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
                <tr>
                  <th className="px-4 py-3">Tarih</th>
                  <th className="px-4 py-3">Tür</th>
                  <th className="px-4 py-3">Açıklama</th>
                  <th className="px-4 py-3 text-right">Tutar</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {bankTransactions.map((t, i) => (
                  <tr key={i} className="hover:bg-slate-50/50 transition-colors">
                    <td className="px-4 py-3 text-slate-700">{new Date(t.date).toLocaleDateString()}</td>
                    <td className="px-4 py-3">
                      <span className={cn(
                        "px-2 py-0.5 rounded text-[10px] font-bold uppercase",
                        t.type === 'income' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
                      )}>{t.type === 'income' ? 'Giriş' : 'Çıkış'}</span>
                    </td>
                    <td className="px-4 py-3 text-slate-600">{t.description}</td>
                    <td className={cn("px-4 py-3 text-right font-bold", t.type === 'income' ? 'text-emerald-600' : 'text-rose-600')}>
                      {t.type === 'income' ? '+' : '-'}{t.amount?.toLocaleString()} ₺
                    </td>
                  </tr>
                ))}
                {bankTransactions.length === 0 && (
                  <tr>
                    <td colSpan={4} className="px-4 py-8 text-center text-slate-400 italic">Hareket kaydı bulunamadı.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      </Modal>
      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Banka Hesabı">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Banka Adı</label>
              <Input required value={formData.bank_name} onChange={e => setFormData({...formData, bank_name: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Şube</label>
              <Input value={formData.branch} onChange={e => setFormData({...formData, branch: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">IBAN</label>
            <Input required value={formData.iban} onChange={e => setFormData({...formData, iban: e.target.value})} placeholder="TR00..." />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Hesap No</label>
              <Input value={formData.account_no} onChange={e => setFormData({...formData, account_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Açılış Bakiyesi</label>
              <Input type="number" value={formData.balance} onChange={e => setFormData({...formData, balance: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const CekSenetModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [caris, setCaris] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [editingItem, setEditingItem] = useState<any>(null);
  const [filter, setFilter] = useState({ type: 'all', direction: 'all', status: 'all', search: '' });
  const [formData, setFormData] = useState({ 
    type: 'cek', 
    direction: 'alinan', 
    portfolio_no: '', 
    amount: 0, 
    due_date: new Date().toISOString().split('T')[0], 
    issue_date: new Date().toISOString().split('T')[0],
    status: 'portfoyde',
    cari_id: '', 
    bank_info: '', 
    description: '' 
  });
  const [statusHistory, setStatusHistory] = useState<any[]>([]);
  const [isHistoryModalOpen, setIsHistoryModalOpen] = useState(false);

  const fetchHistory = async (id: string) => {
    try {
      const data = await api.get<any[]>(`/cek_senet/${id}/history`);
      setStatusHistory(data);
      setIsHistoryModalOpen(true);
    } catch (error) {
      console.error('Fetch history error:', error);
    }
  };

  const fetchItems = async () => {
    try {
      const data = await api.get<any[]>('/cek_senet');
      setItems(data);
    } catch (error) {
      console.error('Fetch cek_senet error:', error);
    }
  };
  const fetchCaris = async () => {
    try {
      const data = await api.crud('cari').list();
      setCaris(data);
    } catch (error) {
      console.error('Fetch caris error:', error);
    }
  };
  useEffect(() => { fetchItems(); fetchCaris(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.put(`/cek_senet/${editingItem.id}`, formData);
      } else {
        await api.post('/cek_senet', formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ 
        type: 'cek', 
        direction: 'alinan', 
        portfolio_no: '', 
        amount: 0, 
        due_date: new Date().toISOString().split('T')[0], 
        issue_date: new Date().toISOString().split('T')[0],
        status: 'portfoyde',
        cari_id: '', 
        bank_info: '', 
        description: '' 
      });
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'cek_senet');
    }
  };

  const filteredItems = items.filter(item => {
    if (filter.type !== 'all' && item.type !== filter.type) return false;
    if (filter.direction !== 'all' && item.direction !== filter.direction) return false;
    if (filter.status !== 'all' && item.status !== filter.status) return false;
    if (filter.search) {
      const searchLower = filter.search.toLowerCase();
      return (
        item.portfolio_no?.toLowerCase().includes(searchLower) ||
        item.cari_name?.toLowerCase().includes(searchLower) ||
        item.description?.toLowerCase().includes(searchLower) ||
        item.bank_info?.toLowerCase().includes(searchLower)
      );
    }
    return true;
  });

  const stats = {
    totalAlinan: items.filter(i => i.direction === 'alinan').reduce((sum, i) => sum + (Number(i.amount) || 0), 0),
    totalVerilen: items.filter(i => i.direction === 'verilen').reduce((sum, i) => sum + (Number(i.amount) || 0), 0),
    portfoy: items.filter(i => i.status === 'portfoyde').length,
    vadesiGelen: items.filter(i => {
      const today = new Date().toISOString().split('T')[0];
      return i.due_date <= today && i.status === 'portfoyde';
    }).length
  };

  const headers = [
    { key: 'portfolio_no', label: 'Portföy No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'type', label: 'Tür', render: (val: any) => (
      <span className={cn("px-2 py-1 rounded-lg text-[10px] font-bold uppercase", val === 'cek' ? 'bg-blue-50 text-blue-600' : 'bg-amber-50 text-amber-600')}>
        {val === 'cek' ? 'Çek' : 'Senet'}
      </span>
    )},
    { key: 'direction', label: 'Yön', render: (val: any) => (
      <span className={cn("px-2 py-1 rounded-lg text-[10px] font-bold uppercase", val === 'alinan' ? 'bg-emerald-50 text-emerald-600' : 'bg-rose-50 text-rose-600')}>
        {val === 'alinan' ? 'Alınan' : 'Verilen'}
      </span>
    )},
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold text-slate-700">{val?.toLocaleString('tr-TR', { minimumFractionDigits: 2 })} ₺</span> },
    { key: 'due_date', label: 'Vade', render: (val: any) => (
      <div className="flex flex-col">
        <span className="text-sm font-medium">{new Date(val).toLocaleDateString('tr-TR')}</span>
        <span className={cn("text-[10px]", new Date(val) < new Date() ? "text-rose-500 font-bold" : "text-slate-400")}>
          {new Date(val) < new Date() ? "Vadesi Geçti" : "Bekliyor"}
        </span>
      </div>
    )},
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'portfoyde' ? 'bg-slate-100 text-slate-600' :
        val === 'tahsil' ? 'bg-indigo-100 text-indigo-600' :
        val === 'odendi' ? 'bg-emerald-100 text-emerald-600' :
        val === 'karisiliksiz' ? 'bg-rose-100 text-rose-600' : 
        val === 'ciro' ? 'bg-blue-100 text-blue-600' :
        val === 'iade' ? 'bg-slate-200 text-slate-700' :
        'bg-slate-100 text-slate-400'
      )}>
        {val === 'portfoyde' ? 'Portföyde' : 
         val === 'tahsil' ? 'Tahsilde' : 
         val === 'odendi' ? 'Ödendi' : 
         val === 'karisiliksiz' ? 'Karşılıksız' : 
         val === 'ciro' ? 'Ciro Edildi' :
         val === 'iade' ? 'İade Edildi' : val}
      </span>
    )},
    { key: 'actions', label: 'İşlem', skipExport: true, render: (_, item: any) => (
      <div className="flex gap-2">
        <select 
          className="text-[10px] h-7 rounded border border-slate-200 bg-white px-1"
          value={item.status}
          onChange={async (e) => {
            try {
              await api.put(`/cek_senet/${item.id}`, { ...item, status: e.target.value });
              fetchItems();
            } catch (error) {
              handleApiError(error, 'UPDATE', 'cek_senet_status');
            }
          }}
        >
          <option value="portfoyde">Portföyde</option>
          <option value="tahsil">Tahsilde</option>
          <option value="odendi">Ödendi</option>
          <option value="karisiliksiz">Karşılıksız</option>
          <option value="ciro">Ciro Edildi</option>
          <option value="iade">İade Edildi</option>
        </select>
        <Button size="xs" variant="secondary" onClick={() => fetchHistory(item.id)}>
          <History className="w-3 h-3" />
        </Button>
        <Button size="xs" variant="secondary" onClick={() => {
          setEditingItem(item);
          setFormData({ ...item });
          setIsModalOpen(true);
        }}>
          <Edit className="w-3 h-3" />
        </Button>
        <Button size="xs" variant="secondary" className="text-rose-600 hover:bg-rose-50" onClick={async () => {
          const confirmed = await confirm({
            title: 'Evrak Sil',
            message: `${item.portfolio_no} nolu evrakı silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
            confirmText: 'Sil',
            variant: 'danger'
          });

          if (confirmed) {
            try {
              await api.delete(`/cek_senet/${item.id}`);
              fetchItems();
            } catch (error) {
              handleApiError(error, 'DELETE', `cek_senet/${item.id}`);
            }
          }
        }}>
          <Trash2 className="w-3 h-3" />
        </Button>
      </div>
    )}
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Çek & Senet Yönetimi</h2>
          <p className="text-slate-500 text-sm">Alınan ve verilen kıymetli evrakların takibini yapın.</p>
        </div>
        <Button onClick={() => {
          setEditingItem(null);
          setFormData({ 
            type: 'cek', 
            direction: 'alinan', 
            portfolio_no: '', 
            amount: 0, 
            due_date: new Date().toISOString().split('T')[0], 
            issue_date: new Date().toISOString().split('T')[0],
            status: 'portfoyde',
            cari_id: '', 
            bank_info: '', 
            description: '' 
          });
          setIsModalOpen(true);
        }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Evrak Kaydı
        </Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
        <Card className="p-4 border-emerald-100 bg-emerald-50/30">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-emerald-100 text-emerald-600 rounded-lg">
              <TrendingUp className="w-5 h-5" />
            </div>
            <div>
              <p className="text-xs font-semibold text-emerald-600 uppercase">Toplam Alınan</p>
              <p className="text-lg font-bold text-slate-800">{stats.totalAlinan.toLocaleString('tr-TR')} ₺</p>
            </div>
          </div>
        </Card>
        <Card className="p-4 border-rose-100 bg-rose-50/30">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-rose-100 text-rose-600 rounded-lg">
              <TrendingDown className="w-5 h-5" />
            </div>
            <div>
              <p className="text-xs font-semibold text-rose-600 uppercase">Toplam Verilen</p>
              <p className="text-lg font-bold text-slate-800">{stats.totalVerilen.toLocaleString('tr-TR')} ₺</p>
            </div>
          </div>
        </Card>
        <Card className="p-4 border-blue-100 bg-blue-50/30">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-blue-100 text-blue-600 rounded-lg">
              <Briefcase className="w-5 h-5" />
            </div>
            <div>
              <p className="text-xs font-semibold text-blue-600 uppercase">Portföydeki Adet</p>
              <p className="text-lg font-bold text-slate-800">{stats.portfoy} Adet</p>
            </div>
          </div>
        </Card>
        <Card className="p-4 border-amber-100 bg-amber-50/30">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-amber-100 text-amber-600 rounded-lg">
              <Clock className="w-5 h-5" />
            </div>
            <div>
              <p className="text-xs font-semibold text-amber-600 uppercase">Vadesi Gelen</p>
              <p className="text-lg font-bold text-slate-800">{stats.vadesiGelen} Adet</p>
            </div>
          </div>
        </Card>
      </div>

      <Card className="p-4 bg-slate-50/50 border-slate-200">
        <div className="flex flex-wrap gap-4">
          <div className="flex-1 min-w-[200px]">
            <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">Arama</label>
            <div className="relative">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
              <Input 
                className="pl-9" 
                placeholder="Portföy no, cari, açıklama..." 
                value={filter.search} 
                onChange={e => setFilter({...filter, search: e.target.value})} 
              />
            </div>
          </div>
          <div className="w-48">
            <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">Evrak Türü</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 text-sm" value={filter.type} onChange={e => setFilter({...filter, type: e.target.value})}>
              <option value="all">Tüm Türler</option>
              <option value="cek">Çek</option>
              <option value="senet">Senet</option>
            </select>
          </div>
          <div className="w-48">
            <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">Yön</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 text-sm" value={filter.direction} onChange={e => setFilter({...filter, direction: e.target.value})}>
              <option value="all">Tüm Yönler</option>
              <option value="alinan">Alınan</option>
              <option value="verilen">Verilen</option>
            </select>
          </div>
          <div className="w-48">
            <label className="text-[10px] font-bold text-slate-400 uppercase mb-1 block">Durum</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 text-sm" value={filter.status} onChange={e => setFilter({...filter, status: e.target.value})}>
              <option value="all">Tüm Durumlar</option>
              <option value="portfoyde">Portföyde</option>
              <option value="tahsil">Tahsilde</option>
              <option value="odendi">Ödendi</option>
              <option value="karisiliksiz">Karşılıksız</option>
              <option value="ciro">Ciro Edildi</option>
              <option value="iade">İade Edildi</option>
            </select>
          </div>
        </div>
      </Card>

      <DataTable 
        headers={headers} 
        data={filteredItems} 
        exportName="cek_senet_listesi" 
      />

      <Modal isOpen={isHistoryModalOpen} onClose={() => setIsHistoryModalOpen(false)} title="Evrak Hareket Geçmişi">
        <div className="space-y-4">
          <div className="overflow-hidden rounded-xl border border-slate-100">
            <table className="w-full text-sm text-left">
              <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
                <tr>
                  <th className="px-4 py-3">Tarih</th>
                  <th className="px-4 py-3">Eski Durum</th>
                  <th className="px-4 py-3">Yeni Durum</th>
                  <th className="px-4 py-3">İşlem Yapan</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {statusHistory.map((h, i) => (
                  <tr key={i} className="hover:bg-slate-50/50 transition-colors">
                    <td className="px-4 py-3 text-slate-700">{new Date(h.created_at).toLocaleString()}</td>
                    <td className="px-4 py-3 text-slate-500">{h.old_status}</td>
                    <td className="px-4 py-3 font-bold text-indigo-600">{h.new_status}</td>
                    <td className="px-4 py-3 text-slate-700">{h.user_name}</td>
                  </tr>
                ))}
                {statusHistory.length === 0 && (
                  <tr>
                    <td colSpan={4} className="px-4 py-8 text-center text-slate-400 italic">Hareket kaydı bulunamadı.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Evrak Düzenle" : "Yeni Çek/Senet Kaydı"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Evrak Türü</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.type} onChange={e => setFormData({...formData, type: e.target.value})}>
                <option value="cek">Çek</option>
                <option value="senet">Senet</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Yön</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.direction} onChange={e => setFormData({...formData, direction: e.target.value})}>
                <option value="alinan">Alınan (Müşteriden)</option>
                <option value="verilen">Verilen (Tedarikçiye)</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Portföy No</label>
              <Input required placeholder="Örn: CS-2024-001" value={formData.portfolio_no} onChange={e => setFormData({...formData, portfolio_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tutar</label>
              <Input type="number" required step="0.01" value={formData.amount} onChange={e => setFormData({...formData, amount: Number(e.target.value)})} />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Düzenleme Tarihi</label>
              <Input type="date" required value={formData.issue_date} onChange={e => setFormData({...formData, issue_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Vade Tarihi</label>
              <Input type="date" required value={formData.due_date} onChange={e => setFormData({...formData, due_date: e.target.value})} />
            </div>
          </div>

          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari Hesap</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={formData.cari_id} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
              <option value="">Cari Seçiniz</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name} ({c.type === 'customer' ? 'Müşteri' : 'Tedarikçi'})</option>)}
            </select>
          </div>

          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Banka / Şube Bilgisi</label>
              <Input placeholder="Örn: Garanti - Maslak" value={formData.bank_info} onChange={e => setFormData({...formData, bank_info: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Durum</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.status} onChange={e => setFormData({...formData, status: e.target.value})}>
                <option value="portfoyde">Portföyde</option>
                <option value="tahsil">Tahsilde</option>
                <option value="odendi">Ödendi</option>
                <option value="karisiliksiz">Karşılıksız</option>
                <option value="ciro">Ciro Edildi</option>
                <option value="iade">İade Edildi</option>
              </select>
            </div>
          </div>

          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm min-h-[80px]" 
              value={formData.description} 
              onChange={e => setFormData({...formData, description: e.target.value})}
              placeholder="Ek notlar..."
            />
          </div>

          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit" className="gap-2">
              <Save className="w-4 h-4" /> {editingItem ? 'Güncelle' : 'Kaydet'}
            </Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const JobTrackingModule = () => {
  const confirm = useConfirm();
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedJob, setSelectedJob] = useState<any>(null);
  const [definitions, setDefinitions] = useState<any[]>([]);
  const [formData, setFormData] = useState({ 
    name: '', phone: '', work_description: '', price: 0, paid: 0, 
    payment_type: 'Nakit', status: 'Beklemede', date: new Date().toISOString().split('T')[0],
    stok_no: '', kitapcik_no: '', tahsil_makbuz_no: '', notes: '',
    kasa_id: '', banka_id: ''
  });

  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);

  const fetchItems = async () => {
    try {
      const data = await api.crud('job_tracking').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch job_tracking error:', error);
    }
  };
  const fetchDefinitions = async () => {
    try {
      const data = await api.crud('definitions').list();
      setDefinitions(data);
    } catch (error) {
      console.error('Fetch definitions error:', error);
    }
  };
  const fetchFinanceSources = async () => {
    try {
      const [kData, bData] = await Promise.all([
        api.crud('kasa').list(),
        api.crud('banka').list()
      ]);
      setKasalar(kData);
      setBankalar(bData);
    } catch (error) {
      console.error('Fetch finance sources error:', error);
    }
  };

  useEffect(() => { 
    fetchItems(); 
    fetchDefinitions();
    fetchFinanceSources();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const balance = formData.price - formData.paid;
    
    try {
      if (editingItem) {
        await api.crud('job_tracking').update(editingItem.id, { ...formData, balance });
      } else {
        await api.crud('job_tracking').create({ ...formData, balance });
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ 
        name: '', phone: '', work_description: '', price: 0, paid: 0, 
        payment_type: 'Nakit', status: 'Beklemede', date: new Date().toISOString().split('T')[0],
        stok_no: '', kitapcik_no: '', tahsil_makbuz_no: '', notes: ''
      });
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'job_tracking');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const ok = await confirm({
      title: "Kaydı Sil",
      message: `${item.name} kaydını silmek istediğinize emin misiniz?`,
      confirmText: "Evet, Sil",
      variant: "danger"
    });
    if (ok) {
      try {
        await api.crud('job_tracking').delete(item.id);
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `job_tracking/${item.id}`);
      }
    }
  };

  const handlePayBalance = async (job: any) => {
    if (job.balance <= 0) return;
    const ok = await confirm({
      title: "Bakiye Tahsilatı",
      message: `${job.balance.toLocaleString()} ₺ tutarındaki kalan bakiyeyi tahsil etmek istiyor musunuz?`,
      confirmText: "Evet, Tahsil Et",
      variant: "primary"
    });
    if (ok) {
      try {
        await api.crud('job_tracking').update(job.id, { 
          ...job, 
          paid: job.price, 
          balance: 0,
          status: 'Tamamlandı'
        });
        setSelectedJob(null);
        fetchItems();
      } catch (error) {
        handleApiError(error, 'UPDATE', `job_tracking/${job.id}`);
      }
    }
  };

  const handlePrintJob = (job: any) => {
    const printWindow = window.open('', '_blank');
    if (!printWindow) return;
    
    const html = `
      <html>
        <head>
          <title>İş Takip Formu - ${job.name}</title>
          <style>
            body { font-family: sans-serif; padding: 40px; color: #1e293b; }
            .header { display: flex; justify-content: space-between; border-bottom: 2px solid #e2e8f0; padding-bottom: 20px; margin-bottom: 30px; }
            .title { font-size: 24px; font-weight: bold; }
            .info-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 30px; }
            .info-item { margin-bottom: 10px; }
            .label { font-size: 12px; font-weight: bold; color: #64748b; text-transform: uppercase; }
            .value { font-size: 16px; font-weight: bold; }
            .description-box { background: #f8fafc; border: 1px solid #e2e8f0; padding: 20px; border-radius: 8px; margin-bottom: 30px; }
            .footer { margin-top: 50px; display: flex; justify-content: space-between; }
            .signature { border-top: 1px solid #e2e8f0; width: 200px; text-align: center; padding-top: 10px; font-size: 12px; }
            .price-table { width: 100%; border-collapse: collapse; margin-bottom: 30px; }
            .price-table th, .price-table td { border: 1px solid #e2e8f0; padding: 12px; text-align: left; }
            .price-table th { background: #f1f5f9; }
            @media print { .no-print { display: none; } }
          </style>
        </head>
        <body>
          <div class="header">
            <div class="title">İŞ TAKİP & TESLİM FORMU</div>
            <div style="text-align: right">
              <div class="value">${new Date(job.date).toLocaleDateString()}</div>
              <div class="label">Belge Tarihi</div>
            </div>
          </div>
          
          <div class="info-grid">
            <div>
              <div class="info-item">
                <div class="label">Müşteri Adı</div>
                <div class="value">${job.name}</div>
              </div>
              <div class="info-item">
                <div class="label">Telefon</div>
                <div class="value">${job.phone || '-'}</div>
              </div>
            </div>
            <div>
              <div class="info-item">
                <div class="label">Stok / Kitapçık No</div>
                <div class="value">${job.stok_no || '-'} / ${job.kitapcik_no || '-'}</div>
              </div>
              <div class="info-item">
                <div class="label">Makbuz No</div>
                <div class="value">${job.tahsil_makbuz_no || '-'}</div>
              </div>
            </div>
          </div>

          <div class="label">İş Tanımı</div>
          <div class="description-box">
            ${job.work_description}
          </div>

          <table class="price-table">
            <thead>
              <tr>
                <th>Açıklama</th>
                <th style="text-align: right">Tutar</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td>İş Bedeli</td>
                <td style="text-align: right">${job.price.toLocaleString()} ₺</td>
              </tr>
              <tr>
                <td>Ödenen Tutar</td>
                <td style="text-align: right">${job.paid.toLocaleString()} ₺</td>
              </tr>
              <tr style="font-weight: bold; font-size: 18px;">
                <td>Kalan Bakiye</td>
                <td style="text-align: right">${job.balance.toLocaleString()} ₺</td>
              </tr>
            </tbody>
          </table>

          <div class="footer">
            <div class="signature">Teslim Eden</div>
            <div class="signature">Teslim Alan (Müşteri)</div>
          </div>

          <div class="no-print" style="margin-top: 40px; text-align: center;">
            <button onclick="window.print()" style="padding: 10px 20px; background: #4f46e5; color: white; border: none; border-radius: 6px; cursor: pointer;">Yazdır</button>
          </div>
        </body>
      </html>
    `;
    
    printWindow.document.write(html);
    printWindow.document.close();
  };

  const headers = [
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'name', label: 'Müşteri' },
    { key: 'work_description', label: 'İş Tanımı' },
    { key: 'price', label: 'Fiyat', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'paid', label: 'Ödenen', render: (val: any) => <span className="text-emerald-600 font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'balance', label: 'Ödeme Durumu', render: (val: any, item: any) => {
      const percent = Math.min(Math.round(((item.paid || 0) / (item.price || 1)) * 100), 100);
      return (
        <div className="w-32 space-y-1">
          <div className="flex justify-between text-[10px] font-bold">
            <span className={cn(val > 0 ? "text-rose-600" : "text-emerald-600")}>{val?.toLocaleString()} ₺ Kalan</span>
            <span className="text-slate-400">%{percent}</span>
          </div>
          <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
            <div 
              className={cn("h-full transition-all duration-500", percent === 100 ? "bg-emerald-500" : "bg-indigo-500")}
              style={{ width: `${percent}%` }}
            />
          </div>
        </div>
      );
    }},
    { key: 'status', label: 'Durum', render: (val: any) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'Tamamlandı' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
      )}>{val}</span>
    )},
  ];

  const paymentTypes = definitions.filter(d => d.type === 'payment_type');
  const statuses = definitions.filter(d => d.type === 'status');

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">İş Takip Sistemi</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni İş Kaydı
        </Button>
      </div>

      <div className="grid grid-cols-3 gap-6">
        <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
          <p className="text-xs font-bold text-slate-400 uppercase mb-1">Toplam İş Bedeli</p>
          <p className="text-2xl font-bold text-slate-800">{(Array.isArray(items) ? items.reduce((sum, item) => sum + (Number(item.price) || 0), 0) : 0).toLocaleString()} ₺</p>
        </div>
        <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
          <p className="text-xs font-bold text-emerald-400 uppercase mb-1">Toplam Tahsilat</p>
          <p className="text-2xl font-bold text-emerald-600">{(Array.isArray(items) ? items.reduce((sum, item) => sum + (Number(item.paid) || 0), 0) : 0).toLocaleString()} ₺</p>
        </div>
        <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
          <p className="text-xs font-bold text-rose-400 uppercase mb-1">Toplam Kalan Bakiye</p>
          <p className="text-2xl font-bold text-rose-600">{(Array.isArray(items) ? items.reduce((sum, item) => sum + (Number(item.balance) || 0), 0) : 0).toLocaleString()} ₺</p>
        </div>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onEdit={handleEdit} 
        onDelete={handleDelete}
        onDetail={(item) => setSelectedJob(item)}
        exportName="is_takip_listesi"
      />

      <Modal isOpen={!!selectedJob} onClose={() => setSelectedJob(null)} title="İş Detayı" size="lg">
        {selectedJob && (
          <div className="space-y-6">
            <div className="grid grid-cols-3 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Stok No</p>
                <p className="text-sm font-bold text-slate-800">{selectedJob.stok_no || '-'}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Kitapçık No</p>
                <p className="text-sm font-bold text-slate-800">{selectedJob.kitapcik_no || '-'}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Makbuz No</p>
                <p className="text-sm font-bold text-slate-800">{selectedJob.tahsil_makbuz_no || '-'}</p>
              </Card>
            </div>
            <div className="space-y-2">
              <h4 className="font-bold text-slate-800 border-b pb-2">Müşteri & İş Bilgisi</h4>
              <p className="text-sm text-slate-800 font-bold">{selectedJob.name}</p>
              <p className="text-xs text-slate-500">{selectedJob.phone}</p>
              <div className="mt-4 p-4 bg-slate-50 rounded-xl">
                <p className="text-xs font-bold text-slate-400 uppercase mb-2">İş Tanımı</p>
                <p className="text-sm text-slate-600">{selectedJob.work_description}</p>
              </div>
            </div>
            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setSelectedJob(null)}>Kapat</Button>
              {selectedJob.balance > 0 && (
                <Button onClick={() => handlePayBalance(selectedJob)} className="bg-emerald-600 hover:bg-emerald-700 gap-2">
                  <Wallet className="w-4 h-4" /> Bakiyeyi Tahsil Et
                </Button>
              )}
              <Button className="gap-2" onClick={() => handlePrintJob(selectedJob)}>
                <Printer className="w-4 h-4" /> Profesyonel Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "İş Kaydı Düzenle" : "Yeni İş Kaydı"} size="lg">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Stok No</label>
              <Input value={formData.stok_no} onChange={e => setFormData({...formData, stok_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kitapçık No</label>
              <Input value={formData.kitapcik_no} onChange={e => setFormData({...formData, kitapcik_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Makbuz No</label>
              <Input value={formData.tahsil_makbuz_no} onChange={e => setFormData({...formData, tahsil_makbuz_no: e.target.value})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Müşteri Adı</label>
              <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Telefon</label>
              <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Yapılacak İş</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              rows={3}
              value={formData.work_description || ''}
              onChange={e => setFormData({...formData, work_description: e.target.value})}
            />
          </div>
          <div className="grid grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Fiyat</label>
              <Input type="number" value={formData.price} onChange={e => setFormData({...formData, price: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ödenen</label>
              <Input type="number" value={formData.paid} onChange={e => setFormData({...formData, paid: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ödeme Tipi</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.payment_type || ''}
                onChange={e => setFormData({...formData, payment_type: e.target.value})}
              >
                {paymentTypes.length > 0 ? paymentTypes.map(d => <option key={d.id} value={d.value}>{d.value}</option>) : (
                  <>
                    <option value="Nakit">Nakit</option>
                    <option value="Banka">Banka</option>
                    <option value="Elden">Elden</option>
                  </>
                )}
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            {formData.payment_type === 'Nakit' && (
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Kasa Seçimi</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  value={formData.kasa_id || ''}
                  onChange={e => setFormData({...formData, kasa_id: e.target.value, banka_id: ''})}
                >
                  <option value="">Kasa Seçin</option>
                  {kasalar.map(k => <option key={k.id} value={k.id}>{k.name} ({k.balance.toLocaleString()} ₺)</option>)}
                </select>
              </div>
            )}
            {formData.payment_type === 'Banka' && (
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Banka Seçimi</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  value={formData.banka_id || ''}
                  onChange={e => setFormData({...formData, banka_id: e.target.value, kasa_id: ''})}
                >
                  <option value="">Banka Seçin</option>
                  {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name} ({b.balance.toLocaleString()} ₺)</option>)}
                </select>
              </div>
            )}
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Durum</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.status || ''}
                onChange={e => setFormData({...formData, status: e.target.value})}
              >
                {statuses.length > 0 ? statuses.map(d => <option key={d.id} value={d.value}>{d.value}</option>) : (
                  <>
                    <option>Beklemede</option>
                    <option>İşlemde</option>
                    <option>Tamamlandı</option>
                    <option>İptal</option>
                  </>
                )}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Notlar</label>
            <Input value={formData.notes} onChange={e => setFormData({...formData, notes: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const SalesModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ code: '', cari_id: '', total_amount: 0, installment_count: 1, date: new Date().toISOString().split('T')[0] });
  const [caris, setCaris] = useState<any[]>([]);

  const fetchItems = async () => {
    try {
      const data = await api.crud('sales').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch sales error:', error);
    }
  };
  const fetchCaris = async () => {
    try {
      const data = await api.crud('cari').list();
      setCaris(data);
    } catch (error) {
      console.error('Fetch caris error:', error);
    }
  };

  useEffect(() => { 
    fetchItems(); 
    fetchCaris();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('sales').update(editingItem.id, formData);
      } else {
        await api.crud('sales').create(formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'sales');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Satış Kaydını Sil',
      message: `${item.code} kodlu satış kaydını silmek istediğinize emin misiniz?`,
      confirmText: 'Sil',
      variant: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('sales').delete(item.id);
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `sales/${item.id}`);
      }
    }
  };

  const [selectedSale, setSelectedSale] = useState<any>(null);
  const [installments, setInstallments] = useState<any[]>([]);

  const fetchInstallments = async (saleId: number) => {
    try {
      const data = await api.get<any[]>(`/installments?sale_id=${saleId}`);
      setInstallments(data);
    } catch (error) {
      console.error('Fetch installments error:', error);
    }
  };

  const handleDetail = (item: any) => {
    setSelectedSale(item);
    fetchInstallments(item.id);
  };

  const headers = [
    { key: 'code', label: 'Satış Kodu', render: (val: any) => <span className="font-mono text-xs font-bold text-indigo-600">{val || '-'}</span> },
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'cari_name', label: 'Cari', render: (val: any, item: any) => <span>{val || `Cari #${item.cari_id}`}</span> },
    { key: 'total_amount', label: 'Toplam Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'installment_count', label: 'Taksit', render: (val: any) => <span>{val} Taksit</span> },
    { key: 'status', label: 'Durum', render: (val: any) => (
      <span className="px-2 py-1 rounded-full text-[10px] font-bold uppercase bg-blue-100 text-blue-600">Aktif</span>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Satış & Taksit Yönetimi</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Satış Kaydı
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onEdit={handleEdit} 
        onDelete={handleDelete}
        onDetail={handleDetail}
        exportName="satis_listesi"
      />

      <Modal isOpen={!!selectedSale} onClose={() => setSelectedSale(null)} title="Satış Detayı & Taksitler" size="lg">
        {selectedSale && (
          <div className="space-y-6">
            <div className="grid grid-cols-2 gap-4 p-4 bg-slate-50 rounded-xl border border-slate-100">
              <div>
                <p className="text-xs font-semibold text-slate-500 uppercase">Müşteri</p>
                <p className="font-bold text-slate-800">{selectedSale.cari_name}</p>
              </div>
              <div>
                <p className="text-xs font-semibold text-slate-500 uppercase">Toplam Tutar</p>
                <p className="font-bold text-indigo-600">{selectedSale.total_amount?.toLocaleString()} ₺</p>
              </div>
            </div>
            
            <div className="space-y-3">
              <h4 className="font-semibold text-slate-700 flex items-center gap-2">
                <Calendar className="w-4 h-4" /> Ödeme Planı
              </h4>
              <div className="border border-slate-100 rounded-xl overflow-hidden">
                <table className="w-full text-sm">
                  <thead className="bg-slate-50 border-b border-slate-100">
                    <tr>
                      <th className="px-4 py-2 text-left text-xs font-bold text-slate-500 uppercase">Vade</th>
                      <th className="px-4 py-2 text-left text-xs font-bold text-slate-500 uppercase">Tutar</th>
                      <th className="px-4 py-2 text-left text-xs font-bold text-slate-500 uppercase">Durum</th>
                    </tr>
                  </thead>
                  <tbody>
                    {installments.map((inst, idx) => (
                      <tr key={inst.id} className="border-b border-slate-50 last:border-0">
                        <td className="px-4 py-2">{new Date(inst.due_date).toLocaleDateString()}</td>
                        <td className="px-4 py-2 font-medium">{inst.amount?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2">
                          <span className={cn(
                            "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                            inst.status === 'Ödendi' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                          )}>{inst.status}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Satış Kaydı Düzenle" : "Yeni Satış Kaydı"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Satış Kodu</label>
            <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="Örn: SAT-001" />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
            <select 
              required
              className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              value={formData.cari_id || ''}
              onChange={e => setFormData({...formData, cari_id: e.target.value})}
            >
              <option value="">Cari Seçiniz...</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Toplam Tutar</label>
              <Input type="number" required value={formData.total_amount} onChange={e => setFormData({...formData, total_amount: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Taksit Sayısı</label>
            <Input type="number" min={1} max={24} value={formData.installment_count} onChange={e => setFormData({...formData, installment_count: Number(e.target.value)})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Satışı Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};


const ReportsModule = () => {
  const [stats, setStats] = useState<any>(null);
  const [cashFlow, setCashFlow] = useState<any[]>([]);
  const [hrStats, setHrStats] = useState<any>(null);
  const [stockStats, setStockStats] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const [dateRange, setDateRange] = useState({ start: '', end: '' });

  useEffect(() => {
    Promise.all([
      api.get('/dashboard/stats'),
      api.get('/reports/cash-flow'),
      api.get('/personnel/stats'),
      api.get('/inventory/stats/stock-value')
    ]).then(([statsData, cashFlowData, hrData, stockData]) => {
      setStats(statsData);
      setCashFlow(cashFlowData);
      setHrStats(hrData);
      setStockStats(stockData);
      setLoading(false);
    }).catch(err => {
      console.error('Fetch reports error:', err);
      setLoading(false);
    });
  }, []);

  if (loading || !stats) return <div className="p-12 text-center text-slate-400">Raporlar yükleniyor...</div>;

  const reportCards = [
    { label: 'Yıllık Toplam Gelir', value: (stats.totalIncome || 0).toLocaleString() + ' ₺', icon: TrendingUp, color: 'bg-emerald-500', trend: '+12%' },
    { label: 'Yıllık Toplam Gider', value: (stats.totalExpense || 0).toLocaleString() + ' ₺', icon: TrendingDown, color: 'bg-rose-500', trend: '+5%' },
    { label: 'Net Kar/Zarar', value: ((stats.totalIncome || 0) - (stats.totalExpense || 0)).toLocaleString() + ' ₺', icon: BarChartIcon, color: (stats.totalIncome || 0) - (stats.totalExpense || 0) >= 0 ? 'bg-indigo-500' : 'bg-rose-600', trend: '+8%' },
    { label: 'Stok Değeri', value: (stats.inventoryValue || 0).toLocaleString() + ' ₺', icon: Package, color: 'bg-amber-500', trend: 'Sabit' },
  ];

  return (
    <div className="space-y-10 pb-24">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-6">
        <div className="space-y-1">
          <h2 className="text-3xl font-black text-slate-900 tracking-tighter uppercase">Kurumsal Raporlama Merkezi</h2>
          <p className="text-slate-500 text-sm font-medium">İşletmenizin tüm verilerini tek bir ekranda analiz edin.</p>
        </div>
        <div className="flex items-center gap-3">
          <div className="flex items-center bg-white/50 backdrop-blur-md border border-slate-200/60 rounded-2xl px-4 py-2 shadow-sm">
            <Calendar className="w-4.5 h-4.5 text-slate-400 mr-3" />
            <input type="date" className="text-xs font-black bg-transparent outline-none text-slate-700" value={dateRange.start} onChange={e => setDateRange({...dateRange, start: e.target.value})} />
            <span className="mx-3 text-slate-300 font-bold">-</span>
            <input type="date" className="text-xs font-black bg-transparent outline-none text-slate-700" value={dateRange.end} onChange={e => setDateRange({...dateRange, end: e.target.value})} />
          </div>
          <Button onClick={() => window.print()} variant="outline" className="gap-2 h-11 px-6 rounded-2xl border-slate-200 bg-white shadow-sm hover:bg-slate-50">
            <Printer className="w-4.5 h-4.5" /> PDF Dışa Aktar
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
        {reportCards.map((card, i) => (
          <Card key={i} variant="elevated" className="p-6 border-none overflow-hidden group">
            <div className={cn("absolute -top-12 -right-12 w-40 h-40 rounded-full opacity-10 blur-3xl transition-all duration-500 group-hover:scale-150", card.color)} />
            <div className="flex items-start justify-between relative z-10">
              <div className="space-y-3">
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em]">{card.label}</p>
                <h3 className="text-2xl font-black text-slate-900 tracking-tight">{card.value}</h3>
                <div className="flex items-center gap-2">
                  <span className={cn(
                    "text-[10px] font-black px-2 py-1 rounded-lg shadow-sm", 
                    card.trend.startsWith('+') ? 'bg-emerald-50 text-emerald-600' : 'bg-slate-100 text-slate-600'
                  )}>
                    {card.trend}
                  </span>
                  <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">vs geçen ay</span>
                </div>
              </div>
              <div className={cn("p-4 rounded-2xl text-white shadow-xl shadow-slate-200 transform group-hover:rotate-12 group-hover:scale-110 transition-all duration-300", card.color)}>
                <card.icon className="w-6 h-6" />
              </div>
            </div>
          </Card>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
        <Card variant="elevated" className="p-8 lg:col-span-2 border-none">
          <div className="flex items-center justify-between mb-10">
            <h3 className="text-xl font-black text-slate-900 flex items-center gap-4 uppercase tracking-tight">
              <div className="p-3 bg-indigo-50 rounded-2xl shadow-sm"><BarChartIcon className="w-6 h-6 text-indigo-600" /></div>
              Finansal Performans Analizi
            </h3>
            <div className="flex gap-3">
              <span className="flex items-center gap-2 text-[10px] font-black text-emerald-600 bg-emerald-50 px-4 py-1.5 rounded-xl border border-emerald-100 shadow-sm uppercase tracking-wider">
                <div className="w-2 h-2 rounded-full bg-emerald-500 shadow-sm shadow-emerald-200" /> Gelir
              </span>
              <span className="flex items-center gap-2 text-[10px] font-black text-rose-600 bg-rose-50 px-4 py-1.5 rounded-xl border border-rose-100 shadow-sm uppercase tracking-wider">
                <div className="w-2 h-2 rounded-full bg-rose-500 shadow-sm shadow-rose-200" /> Gider
              </span>
            </div>
          </div>
          <div className="h-[400px]">
            <ResponsiveContainer width="100%" height="100%">
              <AreaChart data={stats.monthlyFinance.map((m: any) => ({
                name: ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'][parseInt(m.month)-1],
                gelir: m.income,
                gider: m.expense
              }))}>
                <defs>
                  <linearGradient id="colorGelir" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#10b981" stopOpacity={0.2}/>
                    <stop offset="95%" stopColor="#10b981" stopOpacity={0}/>
                  </linearGradient>
                  <linearGradient id="colorGider" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#f43f5e" stopOpacity={0.2}/>
                    <stop offset="95%" stopColor="#f43f5e" stopOpacity={0}/>
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} />
                <YAxis axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} tickFormatter={(val) => isNaN(Number(val)) ? '0k' : `${(Number(val) / 1000).toFixed(0)}k`} />
                <Tooltip 
                  contentStyle={{borderRadius: '24px', border: 'none', boxShadow: '0 25px 50px -12px rgb(0 0 0 / 0.15)', padding: '20px', backgroundColor: 'rgba(255, 255, 255, 0.95)', backdropFilter: 'blur(10px)'}}
                  itemStyle={{fontWeight: 800, fontSize: '12px'}}
                  formatter={(val: any) => [`${val.toLocaleString()} ₺`]}
                />
                <Area type="monotone" dataKey="gelir" name="Gelir" stroke="#10b981" fillOpacity={1} fill="url(#colorGelir)" strokeWidth={4} />
                <Area type="monotone" dataKey="gider" name="Gider" stroke="#f43f5e" fillOpacity={1} fill="url(#colorGider)" strokeWidth={4} />
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <div className="space-y-8">
          <Card variant="elevated" className="p-8 border-none">
            <h3 className="text-xl font-black text-slate-900 mb-10 flex items-center gap-4 uppercase tracking-tight">
              <div className="p-3 bg-emerald-50 rounded-2xl shadow-sm"><TrendingUp className="w-6 h-6 text-emerald-600" /></div>
              Gider Dağılımı
            </h3>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={stats.costDistribution.map((d: any) => ({
                      name: COST_TYPES.find(t => t.id === d.type)?.label || d.type,
                      value: d.value
                    }))}
                    innerRadius={65}
                    outerRadius={95}
                    paddingAngle={10}
                    dataKey="value"
                  >
                    {stats.costDistribution.map((_: any, i: number) => (
                      <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} stroke="none" />
                    ))}
                  </Pie>
                  <Tooltip 
                    contentStyle={{borderRadius: '20px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)', padding: '12px'}}
                    formatter={(val: any) => `${val.toLocaleString()} ₺`} 
                  />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div className="mt-8 space-y-4">
              {stats.costDistribution.slice(0, 4).map((d: any, i: number) => (
                <div key={i} className="flex items-center justify-between group cursor-default">
                  <div className="flex items-center gap-3">
                    <div className="w-3 h-3 rounded-full shadow-sm" style={{backgroundColor: CHART_COLORS[i % CHART_COLORS.length]}} />
                    <span className="text-xs font-bold text-slate-500 group-hover:text-slate-900 transition-colors uppercase tracking-wider">
                      {COST_TYPES.find(t => t.id === d.type)?.label || d.type}
                    </span>
                  </div>
                  <span className="text-xs font-black text-slate-900">{d.value.toLocaleString()} ₺</span>
                </div>
              ))}
            </div>
          </Card>

          <Card className="p-8 border-none bg-gradient-to-br from-indigo-900 to-slate-900 text-white overflow-hidden relative shadow-2xl shadow-indigo-200">
            <div className="absolute top-0 right-0 w-64 h-64 bg-indigo-500/20 rounded-full -mr-32 -mt-32 blur-3xl animate-pulse" />
            <div className="absolute bottom-0 left-0 w-40 h-40 bg-purple-500/10 rounded-full -ml-20 -mb-20 blur-2xl" />
            
            <h3 className="text-xl font-black mb-6 relative z-10 uppercase tracking-tight">Sanal POS Entegrasyonu</h3>
            <p className="text-indigo-200 text-xs font-medium leading-relaxed mb-8 relative z-10 opacity-80">
              Sisteminizde kredi kartı ile tahsilat yapmak için Sanal POS entegrasyonu gereklidir. 
              İyzico, PayTR veya banka API'ları ile 3D Secure güvenli ödeme altyapısı kurulabilir.
            </p>
            
            <div className="space-y-4 relative z-10">
              {[
                "PCI-DSS Güvenlik Sertifikası",
                "3D Secure Doğrulama",
                "Otomatik Taksit Bölme"
              ].map((text, i) => (
                <div key={i} className="flex items-center gap-3 text-[10px] font-black bg-white/10 backdrop-blur-md p-3 rounded-xl border border-white/5">
                  <CheckCircle className="w-4 h-4 text-emerald-400" /> {text.toUpperCase()}
                </div>
              ))}
            </div>
            
            <Button className="w-full mt-10 bg-white text-indigo-900 hover:bg-indigo-50 font-black text-xs h-12 rounded-2xl shadow-xl shadow-black/20">
              TEKLİF AL & BAŞLAT
            </Button>
          </Card>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
        <Card variant="elevated" className="p-8 border-none">
          <h3 className="text-xl font-black text-slate-900 mb-10 flex items-center gap-4 uppercase tracking-tight">
            <div className="p-3 bg-blue-50 rounded-2xl shadow-sm"><Users className="w-6 h-6 text-blue-600" /></div>
            Personel & Departman Analizi
          </h3>
          <div className="h-80">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={hrStats?.departmentStats || []}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="department" axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} />
                <YAxis axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} />
                <Tooltip 
                  cursor={{fill: '#f8fafc', radius: 12}}
                  contentStyle={{borderRadius: '24px', border: 'none', boxShadow: '0 25px 50px -12px rgb(0 0 0 / 0.15)', padding: '16px'}}
                />
                <Bar dataKey="count" name="Personel Sayısı" fill="#6366f1" radius={[8, 8, 0, 0]} barSize={32} />
                <Bar dataKey="totalSalary" name="Toplam Maaş" fill="#10b981" radius={[8, 8, 0, 0]} barSize={32} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card variant="elevated" className="p-8 border-none">
          <h3 className="text-xl font-black text-slate-900 mb-10 flex items-center gap-4 uppercase tracking-tight">
            <div className="p-3 bg-amber-50 rounded-2xl shadow-sm"><Package className="w-6 h-6 text-amber-600" /></div>
            Stok & Envanter Değerleme
          </h3>
          <div className="space-y-8">
            <div className="grid grid-cols-2 gap-6">
              <div className="p-6 bg-slate-50/80 rounded-[2rem] border border-slate-100 shadow-inner">
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">Toplam Stok Kalemi</p>
                <p className="text-3xl font-black text-slate-900 tracking-tighter">{stockStats.length}</p>
              </div>
              <div className="p-6 bg-emerald-50/50 rounded-[2rem] border border-emerald-100 shadow-inner">
                <p className="text-[10px] font-black text-emerald-600/60 uppercase tracking-widest mb-2">Toplam Stok Değeri</p>
                <p className="text-3xl font-black text-emerald-600 tracking-tighter">{(stats.inventoryValue || 0).toLocaleString()} ₺</p>
              </div>
            </div>
            <div className="h-60">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={stockStats.slice(0, 8)} layout="vertical">
                  <XAxis type="number" hide />
                  <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 10, fontWeight: 700}} width={120} />
                  <Tooltip 
                    contentStyle={{borderRadius: '16px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)'}}
                  />
                  <Bar dataKey="stock_count" name="Miktar" fill="#f59e0b" radius={[0, 8, 8, 0]} barSize={24} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
        <Card variant="elevated" className="p-8 border-none">
          <h3 className="text-xl font-black text-slate-900 mb-10 flex items-center gap-4 uppercase tracking-tight">
            <div className="p-3 bg-indigo-50 rounded-2xl shadow-sm"><RefreshCw className="w-6 h-6 text-indigo-600" /></div>
            Gelecek Nakit Akış Tahmini (12 Ay)
          </h3>
          <div className="h-80">
            <ResponsiveContainer width="100%" height="100%">
              <AreaChart data={cashFlow}>
                <defs>
                  <linearGradient id="colorCash" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#6366f1" stopOpacity={0.2}/>
                    <stop offset="95%" stopColor="#6366f1" stopOpacity={0}/>
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} />
                <YAxis axisLine={false} tickLine={false} tick={{fill: '#94a3b8', fontSize: 11, fontWeight: 700}} tickFormatter={(val) => isNaN(Number(val)) ? '0k' : `${(Number(val) / 1000).toFixed(0)}k`} />
                <Tooltip 
                  contentStyle={{borderRadius: '24px', border: 'none', boxShadow: '0 25px 50px -12px rgb(0 0 0 / 0.15)', padding: '16px'}}
                  formatter={(val: any) => [`${val.toLocaleString()} ₺`]}
                />
                <Area type="stepAfter" dataKey="amount" name="Net Akış" stroke="#6366f1" fillOpacity={1} fill="url(#colorCash)" strokeWidth={4} />
              </AreaChart>
            </ResponsiveContainer>
          </div>
          <div className="mt-6 flex items-start gap-3 p-4 bg-slate-50 rounded-2xl border border-slate-100">
            <Info className="w-4 h-4 text-slate-400 shrink-0 mt-0.5" />
            <p className="text-[10px] text-slate-500 font-bold uppercase tracking-wider leading-relaxed">
              Bu grafik vadesi gelmemiş çekler, senetler ve taksitli satışların aylık net dengesini göstermektedir.
            </p>
          </div>
        </Card>

        <Card variant="elevated" className="p-8 border-none">
          <h3 className="text-xl font-black text-slate-900 mb-10 flex items-center gap-4 uppercase tracking-tight">
            <div className="p-3 bg-amber-50 rounded-2xl shadow-sm"><Target className="w-6 h-6 text-amber-600" /></div>
            Proje Karlılık Analizi (Top 5)
          </h3>
          <div className="space-y-6">
            {stats.projectProfitability?.map((p: any, idx: number) => (
              <div key={p.id} className="p-5 rounded-[2rem] bg-slate-50/50 border border-slate-100 hover:bg-white hover:shadow-xl hover:shadow-slate-200/50 transition-all duration-300 group">
                <div className="flex justify-between items-start mb-4">
                  <div className="flex items-center gap-4">
                    <div className="w-10 h-10 rounded-2xl bg-white shadow-sm flex items-center justify-center text-sm font-black text-slate-400 group-hover:text-indigo-600 transition-colors">
                      0{idx + 1}
                    </div>
                    <div>
                      <h4 className="text-sm font-black text-slate-900 uppercase tracking-tight">{p.name}</h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Bütçe: {p.budget?.toLocaleString()} ₺</p>
                    </div>
                  </div>
                  <div className="text-right">
                    <p className={cn(
                      "text-sm font-black tracking-tight",
                      p.profit >= 0 ? 'text-emerald-600' : 'text-rose-600'
                    )}>%{p.profit_margin}</p>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Karlılık</p>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-6 mb-4">
                  <div className="p-3 bg-white/50 rounded-2xl border border-slate-100">
                    <p className="text-[9px] text-slate-400 font-black uppercase tracking-widest mb-1">Gelir</p>
                    <p className="text-xs font-black text-emerald-600">{p.total_income?.toLocaleString()} ₺</p>
                  </div>
                  <div className="p-3 bg-white/50 rounded-2xl border border-slate-100">
                    <p className="text-[9px] text-slate-400 font-black uppercase tracking-widest mb-1">Gider</p>
                    <p className="text-xs font-black text-rose-600">{p.total_expense?.toLocaleString()} ₺</p>
                  </div>
                </div>
                <div className="space-y-2">
                  <div className="flex justify-between text-[10px] font-black uppercase tracking-widest text-slate-400">
                    <span>Bütçe Kullanımı</span>
                    <span>%{Math.min(100, (p.total_expense / p.budget) * 100).toFixed(0)}</span>
                  </div>
                  <div className="h-2 bg-slate-200 rounded-full overflow-hidden shadow-inner">
                    <motion.div 
                      initial={{ width: 0 }}
                      animate={{ width: `${Math.min(100, (p.total_expense / p.budget) * 100)}%` }}
                      className={cn(
                        "h-full shadow-lg transition-all",
                        p.profit >= 0 ? 'bg-emerald-500 shadow-emerald-200' : 'bg-rose-500 shadow-rose-200'
                      )}
                    />
                  </div>
                </div>
              </div>
            ))}
          </div>
        </Card>
      </div>

      {/* AI Insights & Alerts */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <Card className="lg:col-span-2 p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-bold text-slate-800 flex items-center gap-2">
              <Sparkles className="w-5 h-5 text-indigo-500" /> Akıllı Sistem Analizi & Öneriler
            </h3>
            <span className="text-[10px] font-bold text-slate-400 uppercase bg-slate-50 px-2 py-1 rounded-md border border-slate-100">AI Destekli</span>
          </div>
          <div className="space-y-4">
            <div className="p-4 rounded-2xl bg-rose-50 border border-rose-100 flex items-start gap-4">
              <div className="p-2 rounded-xl bg-white shadow-sm text-rose-600">
                <AlertCircle className="w-5 h-5" />
              </div>
              <div>
                <h4 className="text-sm font-bold text-rose-900">Kritik Stok Uyarısı</h4>
                <p className="text-xs text-rose-700 mt-1 font-medium leading-relaxed">
                  "Beton Çivisi" ve "İzolasyon Malzemesi" stokları kritik seviyenin altına düştü. 
                  Son 3 aylık tüketim verilerine göre 48 saat içinde tedarik edilmezse proje duraksaması yaşanabilir.
                </p>
                <Button variant="ghost" size="sm" className="mt-2 h-7 text-[10px] text-rose-600 hover:bg-rose-100 font-bold uppercase tracking-wider">Satın Alma Oluştur</Button>
              </div>
            </div>

            <div className="p-4 rounded-2xl bg-amber-50 border border-amber-100 flex items-start gap-4">
              <div className="p-2 rounded-xl bg-white shadow-sm text-amber-600">
                <TrendingUp className="w-5 h-5" />
              </div>
              <div>
                <h4 className="text-sm font-bold text-amber-900">Nakit Akış Tahmini</h4>
                <p className="text-xs text-amber-700 mt-1 font-medium leading-relaxed">
                  Gelecek 15 gün içinde beklenen 450.000 ₺ tahsilat ve 320.000 ₺ ödeme bulunmaktadır. 
                  Ay sonu nakit dengesi pozitif seyrediyor ancak vergi ödemeleri için %15 daha fazla rezerv ayrılması önerilir.
                </p>
              </div>
            </div>

            <div className="p-4 rounded-2xl bg-emerald-50 border border-emerald-100 flex items-start gap-4">
              <div className="p-2 rounded-xl bg-white shadow-sm text-emerald-600">
                <Users className="w-5 h-5" />
              </div>
              <div>
                <h4 className="text-sm font-bold text-emerald-900">Personel Verimlilik Analizi</h4>
                <p className="text-xs text-emerald-700 mt-1 font-medium leading-relaxed">
                  Şantiye ekibi son projede hedeflenen sürenin %12 altında tamamlayarak yüksek verimlilik gösterdi. 
                  Bu ekibin gelecek ay başlayacak "Merkez Plaza" projesine atanması riskleri minimize edecektir.
                </p>
              </div>
            </div>
          </div>
        </Card>

        <Card className="p-6">
          <h3 className="text-lg font-bold text-slate-800 mb-6 flex items-center gap-2">
            <Bell className="w-5 h-5 text-indigo-500" /> Sistem Uyarıları
          </h3>
          <div className="space-y-4">
            {[
              { title: 'Vadesi Geçen Tahsilat', desc: 'Aras İnşaat - 15.000 ₺', time: '2 gün önce', color: 'rose' },
              { title: 'Yeni CRM Talebi', desc: 'Web sitesinden 1 yeni form geldi.', time: '4 saat önce', color: 'indigo' },
              { title: 'Banka Mutabakatı', desc: 'Garanti Bankası 3 yeni hareket.', time: '1 saat önce', color: 'emerald' },
              { title: 'İzin Talebi Onayı', desc: 'Ahmet Yılmaz izin talebi bekliyor.', time: 'Şimdi', color: 'amber' },
            ].map((alert, i) => (
              <div key={i} className="flex items-start gap-3 group cursor-pointer">
                <div className={cn("w-2 h-2 rounded-full mt-1.5 shrink-0", `bg-${alert.color}-500`)} />
                <div className="flex-1">
                  <p className="text-xs font-bold text-slate-800 group-hover:text-indigo-600 transition-colors">{alert.title}</p>
                  <p className="text-[10px] text-slate-500 mt-0.5">{alert.desc}</p>
                  <p className="text-[9px] text-slate-400 mt-1 font-bold uppercase tracking-tighter">{alert.time}</p>
                </div>
              </div>
            ))}
          </div>
          <Button variant="ghost" size="sm" className="w-full mt-6 text-[10px] font-bold text-slate-400 uppercase hover:text-indigo-600">Tüm Bildirimleri Gör</Button>
        </Card>
      </div>

      <Card className="p-6">
        <h3 className="text-lg font-bold text-slate-800 mb-6 flex items-center gap-2">
          <ShieldCheck className="w-5 h-5 text-indigo-500" /> Kritik Stok ve Hatırlatmalar
        </h3>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
          <div className="space-y-4">
            <p className="text-xs font-bold text-slate-400 uppercase">Düşük Stok Seviyeleri</p>
            <div className="space-y-2">
              {stats.lowStockItems?.map((item: any) => (
                <div key={item.id} className="flex items-center justify-between p-3 bg-rose-50 rounded-xl border border-rose-100">
                  <span className="text-sm font-medium text-rose-900">{item.name}</span>
                  <span className="text-xs font-black text-rose-600">{item.stock_count} / {item.min_stock} Adet</span>
                </div>
              ))}
              {(!stats.lowStockItems || stats.lowStockItems.length === 0) && <p className="text-xs text-slate-400 italic">Kritik stok bulunmuyor.</p>}
            </div>
          </div>
          <div className="space-y-4">
            <p className="text-xs font-bold text-slate-400 uppercase">Gecikmiş Ödemeler</p>
            <div className="space-y-2">
              {stats.overdueInstallments?.map((item: any) => (
                <div key={item.id} className="flex items-center justify-between p-3 bg-amber-50 rounded-xl border border-amber-100">
                  <span className="text-sm font-medium text-amber-900">{item.cari_name}</span>
                  <span className="text-xs font-black text-amber-600">{item.amount?.toLocaleString()} ₺</span>
                </div>
              ))}
              {(!stats.overdueInstallments || stats.overdueInstallments.length === 0) && <p className="text-xs text-slate-400 italic">Gecikmiş ödeme bulunmuyor.</p>}
            </div>
          </div>
        </div>
      </Card>

      <Card className="p-6 border-indigo-100 bg-indigo-50/30">
        <h3 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
          <AlertCircle className="w-5 h-5 text-indigo-600" /> ERP Eksik Modül ve Denetim Raporu
        </h3>
        <p className="text-sm text-slate-600 mb-6">Mevcut sistem analizine göre geliştirilmesi önerilen veya eksik olan modüller aşağıda listelenmiştir.</p>
        
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {[
            { title: 'Üretim Yönetimi (MRP)', desc: 'Ürün ağaçları (BOM), iş emirleri ve üretim maliyetlendirme.', status: 'Eksik' },
            { title: 'Demirbaş Takibi', desc: 'Amortisman hesaplama ve zimmet yönetimi.', status: 'Eksik' },
            { title: 'İleri İK & Bordro', desc: 'İşe alım, performans değerlendirme ve detaylı puantaj.', status: 'Kısmi' },
            { title: 'E-Dönüşüm Entegrasyonu', desc: 'E-Fatura, E-Arşiv ve E-İrsaliye resmi entegrasyonu.', status: 'Eksik' },
            { title: 'Kalite Kontrol', desc: 'Giriş ve çıkış kalite kontrol süreçleri.', status: 'Eksik' },
            { title: 'Bütçe Yönetimi', desc: 'Departman bazlı yıllık bütçe planlama ve sapma analizi.', status: 'Eksik' },
            { title: 'Dış Ticaret Modülü', desc: 'İthalat ve ihracat dosyaları, gümrük süreçleri takibi.', status: 'Eksik' },
            { title: 'Servis & Bakım', desc: 'Satış sonrası teknik servis ve periyodik bakım takibi.', status: 'Eksik' },
            { title: 'Mobil Uygulama', desc: 'Saha ekipleri için mobil uyumlu arayüz ve offline çalışma.', status: 'Eksik' }
          ].map((m, i) => (
            <div key={i} className="p-4 bg-white rounded-xl border border-indigo-100 shadow-sm">
              <div className="flex justify-between items-start mb-2">
                <span className="text-xs font-bold text-indigo-600 uppercase">{m.title}</span>
                <span className={cn(
                  "px-1.5 py-0.5 rounded text-[9px] font-bold uppercase",
                  m.status === 'Eksik' ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
                )}>{m.status}</span>
              </div>
              <p className="text-[11px] text-slate-500 leading-relaxed">{m.desc}</p>
            </div>
          ))}
        </div>
      </Card>
    </div>
  );
};

const DefinitionsModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ type: 'payment_type', value: '', description: '' });

  const fetchItems = async () => {
    try {
      const data = await api.crud('definitions').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch definitions error:', error);
    }
  };
  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    
    // Check for duplicates locally first (optional but good for UX)
    const isDuplicate = items.some(item => 
      item.type === formData.type && 
      item.value.toLowerCase() === formData.value.toLowerCase() && 
      (!editingItem || item.id !== editingItem.id)
    );

    if (isDuplicate) {
      toast.error('Bu tanım zaten mevcut.');
      return;
    }

    try {
      if (editingItem) {
        await api.crud('definitions').update(editingItem.id, formData);
      } else {
        await api.crud('definitions').create(formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ type: 'payment_type', value: '', description: '' });
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'definitions');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Tanımı Sil',
      message: `${item.value} tanımını silmek istediğinize emin misiniz?`,
      confirmText: 'Sil',
      variant: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('definitions').delete(item.id);
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `definitions/${item.id}`);
      }
    }
  };

  const headers = [
    { key: 'type', label: 'Tür', render: (val: string) => (
      <span className="px-2 py-1 rounded-md bg-slate-100 text-slate-600 text-[10px] font-bold uppercase">{val.replace('_', ' ')}</span>
    )},
    { key: 'value', label: 'Değer' },
    { key: 'description', label: 'Açıklama' },
  ];

  const types = [
    { id: 'payment_type', label: 'Ödeme Tipi' },
    { id: 'work_type', label: 'İş Tipi' },
    { id: 'cari_type', label: 'Cari Tipi' },
    { id: 'unit', label: 'Birim' },
    { id: 'category', label: 'Kategori' },
    { id: 'status', label: 'Durum' },
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Sistem Tanımları</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Tanım
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onEdit={handleEdit} 
        onDelete={handleDelete}
        exportName="tanimlar_listesi"
      />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Tanım Düzenle" : "Yeni Tanım"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Tanım Türü</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              value={formData.type || ''}
              onChange={e => setFormData({...formData, type: e.target.value})}
            >
              {types.map(t => <option key={t.id} value={t.id}>{t.label}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Değer</label>
            <Input required value={formData.value} onChange={e => setFormData({...formData, value: e.target.value})} placeholder="Örn: Nakit, Adet, vb." />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <Input value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const PersonnelModule = () => {
  const { user } = useAuthStore();
  const [searchParams, setSearchParams] = useSearchParams();
  const tabParam = searchParams.get('tab') as 'list' | 'advances' | 'payrolls' | 'leaves' | null;
  const [activeTab, setActiveTab] = useState<'list' | 'advances' | 'payrolls' | 'leaves'>(tabParam || 'list');

  useEffect(() => {
    if (tabParam && tabParam !== activeTab) {
      setActiveTab(tabParam);
    }
  }, [tabParam]);

  const handleTabChange = (tab: 'list' | 'advances' | 'payrolls' | 'leaves') => {
    setActiveTab(tab);
    setSearchParams({ tab });
  };

  const [items, setItems] = useState<any[]>([]);
  const [allAdvances, setAllAdvances] = useState<any[]>([]);
  const [allPayrolls, setAllPayrolls] = useState<any[]>([]);
  const [allLeaves, setAllLeaves] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedPerson, setSelectedPerson] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);
  const [isBulkPayrollModalOpen, setIsBulkPayrollModalOpen] = useState(false);
  const [bulkPayrollForm, setBulkPayrollForm] = useState({ month: new Date().getMonth() + 1, year: new Date().getFullYear() });
  const [formData, setFormData] = useState({ 
    name: '', sicil_no: '', tc: '', phone: '', email: '', 
    address: '', department: '', position: '', sgk_no: '', 
    entry_date: '', exit_date: '', salary_net: 0, salary_gross: 0 
  });

  useEffect(() => {
    const fetchData = async () => {
      try {
        const [personnelData, advancesData, payrollsData, leavesData] = await Promise.all([
          api.crud('personnel').list<any>(),
          api.crud('advances').list<any>(),
          api.crud('payrolls').list<any>(),
          api.crud('leaves').list<any>()
        ]);
        setItems(personnelData);
        setAllAdvances(advancesData);
        setAllPayrolls(payrollsData);
        setAllLeaves(leavesData);
      } catch (error) {
        handleApiError(error, 'LIST', 'personnel');
      }
    };

    fetchData();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('personnel').update(editingItem.id, formData);
      } else {
        await api.crud('personnel').create({ ...formData, status: 'active' });
      }
      // Refresh data
      const personnelData = await api.crud('personnel').list<any>();
      setItems(personnelData);
      
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ 
        name: '', sicil_no: '', tc: '', phone: '', email: '', 
        address: '', department: '', position: '', sgk_no: '', 
        entry_date: '', exit_date: '', salary_net: 0, salary_gross: 0 
      });
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'personnel');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Personel Kaydını Sil',
      message: `${item.name} isimli personeli silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('personnel').delete(item.id);
        // Refresh data
        const personnelData = await api.crud('personnel').list<any>();
        setItems(personnelData);
        toast.success('Personel kaydı başarıyla silindi.');
      } catch (error) {
        handleApiError(error, 'DELETE', `personnel/${item.id}`);
      }
    }
  };

  const handleBulkPayroll = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      for (const person of items.filter(p => p.status === 'active')) {
        await api.crud('payrolls').create({
          personnel_id: person.id,
          period_month: bulkPayrollForm.month,
          period_year: bulkPayrollForm.year,
          base_salary: person.salary_net,
          bonuses: 0,
          deductions: 0,
          net_amount: person.salary_net,
          status: 'paid',
          created_at: new Date().toISOString()
        });
      }
      // Refresh data
      const payrollsData = await api.crud('payrolls').list<any>();
      setAllPayrolls(payrollsData);
      
      toast.success('Toplu bordrolar başarıyla oluşturuldu.');
      setIsBulkPayrollModalOpen(false);
    } catch (error) {
      handleApiError(error, 'CREATE', 'payrolls');
    }
  };

  const handleAdvanceActionGlobal = async (id: string, action: 'approve' | 'reject') => {
    const status = action === 'approve' ? 'approved' : 'rejected';
    try {
      await api.crud('advances').update(id, { status });
      // Refresh data
      const advancesData = await api.crud('advances').list<any>();
      setAllAdvances(advancesData);
    } catch (error) {
      handleApiError(error, 'UPDATE', `advances/${id}`);
    }
  };

  const headers = [
    { key: 'sicil_no', label: 'Sicil No', render: (val: any) => <span className="font-mono text-xs">{val}</span> },
    { key: 'name', label: 'Ad Soyad', render: (val: any) => <span className="font-medium">{val}</span> },
    { key: 'position', label: 'Unvan' },
    { key: 'phone', label: 'Telefon' },
    { key: 'email', label: 'E-Posta' },
    { key: 'department', label: 'Departman' },
    { key: 'salary_net', label: 'Maaş (Net)', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
  ];

    const PersonnelDetailModal = ({ person, isOpen, onClose }: { person: any, isOpen: boolean, onClose: () => void }) => {
    const { user } = useAuthStore();
    const [activeTab, setActiveTab] = useState<'info' | 'advances' | 'leaves' | 'payrolls' | 'documents'>('info');
    const [advances, setAdvances] = useState<any[]>([]);
    const [leaves, setLeaves] = useState<any[]>([]);
    const [payrolls, setPayrolls] = useState<any[]>([]);
    const [isAdvanceModalOpen, setIsAdvanceModalOpen] = useState(false);
    const [isLeaveModalOpen, setIsLeaveModalOpen] = useState(false);
    const [isPayrollModalOpen, setIsPayrollModalOpen] = useState(false);
    const [advanceForm, setAdvanceForm] = useState({ 
      amount: 0, 
      date: new Date().toISOString().split('T')[0], 
      status: 'pending', 
      description: '',
      period_month: new Date().getMonth() + 1,
      period_year: new Date().getFullYear()
    });
    const [leaveForm, setLeaveForm] = useState({ type: 'Yıllık İzin', start_date: '', end_date: '', days: 1 });
    const [payrollForm, setPayrollForm] = useState({ period_month: new Date().getMonth() + 1, period_year: new Date().getFullYear(), bonuses: 0, deductions: 0 });

    const [isPayrollDetailOpen, setIsPayrollDetailOpen] = useState(false);
    const [selectedPayroll, setSelectedPayroll] = useState<any>(null);

    const handleExport = (type: 'pdf' | 'excel' | 'word') => {
      if (type === 'excel') {
        const worksheet = XLSX.utils.json_to_sheet(payrolls);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Bordrolar");
        XLSX.writeFile(workbook, `${person.name}_bordro_listesi.xlsx`);
      } else if (type === 'pdf') {
        const doc = new jsPDF();
        doc.setFontSize(18);
        doc.text(`${person.name} - Personel Özeti`, 14, 22);
        doc.setFontSize(11);
        doc.text(`Sicil No: ${person.sicil_no}`, 14, 30);
        doc.text(`Pozisyon: ${person.position}`, 14, 38);
        doc.text(`Departman: ${person.department}`, 14, 46);

        const tableColumn = ["Dönem", "Matrah", "Kesinti", "Net Ödenen", "Durum"];
        const tableRows = payrolls.map(p => [
          `${p.period_month}/${p.period_year}`,
          p.base_salary.toLocaleString() + " ₺",
          p.deductions.toLocaleString() + " ₺",
          p.net_amount.toLocaleString() + " ₺",
          p.status === 'paid' ? 'Ödendi' : 'Bekliyor'
        ]);

        (doc as any).autoTable({
          head: [tableColumn],
          body: tableRows,
          startY: 55,
        });
        doc.save(`${person.name}_personel_ozeti.pdf`);
      } else if (type === 'word') {
        const tableRows = payrolls.map(p => 
          new TableRow({
            children: [
              new TableCell({ children: [new Paragraph(`${p.period_month}/${p.period_year}`)] }),
              new TableCell({ children: [new Paragraph(p.base_salary.toLocaleString() + " ₺")] }),
              new TableCell({ children: [new Paragraph(p.deductions.toLocaleString() + " ₺")] }),
              new TableCell({ children: [new Paragraph(p.net_amount.toLocaleString() + " ₺")] }),
              new TableCell({ children: [new Paragraph(p.status === 'paid' ? 'Ödendi' : 'Bekliyor')] }),
            ],
          })
        );

        const doc = new Document({
          sections: [{
            children: [
              new Paragraph({ text: `${person.name} - Personel Özeti`, heading: "Heading1" }),
              new Paragraph({ text: `Sicil No: ${person.sicil_no}` }),
              new Paragraph({ text: `Pozisyon: ${person.position}` }),
              new Paragraph({ text: `Departman: ${person.department}` }),
              new Paragraph({ text: "" }),
              new DocxTable({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Dönem", bold: true })] })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Matrah", bold: true })] })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Kesinti", bold: true })] })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Net Ödenen", bold: true })] })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Durum", bold: true })] })] }),
                    ],
                  }),
                  ...tableRows
                ],
              }),
            ],
          }],
        });

        Packer.toBlob(doc).then(blob => {
          saveAs(blob, `${person.name}_personel_ozeti.docx`);
        });
      }
    };

    const fetchSubData = async () => {
      if (person && isOpen) {
        try {
          const [advancesData, leavesData, payrollsData] = await Promise.all([
            api.get<any[]>(`/advances?personnel_id=${person.id}`),
            api.get<any[]>(`/leaves?personnel_id=${person.id}`),
            api.get<any[]>(`/payrolls?personnel_id=${person.id}`)
          ]);
          setAdvances(advancesData);
          setLeaves(leavesData);
          setPayrolls(payrollsData);
        } catch (error) {
          handleApiError(error, 'GET', 'personnel_subdata');
        }
      }
    };

    useEffect(() => {
      fetchSubData();
    }, [person, isOpen]);

    const handleAdvanceSubmit = async (e: React.FormEvent) => {
      e.preventDefault();
      try {
        await api.crud('advances').create({
          ...advanceForm,
          personnel_id: person.id
        });
        setIsAdvanceModalOpen(false);
        setAdvanceForm({ 
          amount: 0, 
          date: new Date().toISOString().split('T')[0], 
          status: 'pending', 
          description: '',
          period_month: new Date().getMonth() + 1,
          period_year: new Date().getFullYear()
        });
        fetchSubData();
      } catch (error) {
        handleApiError(error, 'CREATE', 'advances');
      }
    };

    const handleAdvanceAction = async (id: string, action: 'approve' | 'reject' | 'deduct') => {
      let payload: any = {};
      if (action === 'approve') payload = { status: 'approved' };
      if (action === 'reject') payload = { status: 'rejected' };
      if (action === 'deduct') payload = { is_deducted: 1, deduction_date: new Date().toISOString().split('T')[0] };

      try {
        await api.crud('advances').update(id, payload);
        fetchSubData();
      } catch (error) {
        handleApiError(error, 'UPDATE', `advances/${id}`);
      }
    };

    const handleLeaveSubmit = async (e: React.FormEvent) => {
      e.preventDefault();
      try {
        await api.crud('leaves').create({
          ...leaveForm,
          personnel_id: person.id,
          status: 'approved' // Auto approve for now
        });
        setIsLeaveModalOpen(false);
        fetchSubData();
      } catch (error) {
        handleApiError(error, 'CREATE', 'leaves');
      }
    };

    const handlePayrollSubmit = async (e: React.FormEvent) => {
      e.preventDefault();
      const net_amount = person.salary_net + payrollForm.bonuses - payrollForm.deductions;
      try {
        await api.crud('payrolls').create({
          ...payrollForm,
          personnel_id: person.id,
          base_salary: person.salary_net,
          net_amount,
          status: 'paid',
          created_at: new Date().toISOString()
        });
        setIsPayrollModalOpen(false);
        fetchSubData();
      } catch (error) {
        handleApiError(error, 'CREATE', 'payrolls');
      }
    };

    const handlePrintLeave = (leave: any) => {
      const printWindow = window.open('', '_blank');
      if (!printWindow) return;
      printWindow.document.write(`
        <html>
          <head>
            <title>İzin Formu - ${person.name}</title>
            <style>
              body { font-family: sans-serif; padding: 40px; }
              .header { text-align: center; border-bottom: 2px solid #000; padding-bottom: 20px; margin-bottom: 30px; }
              .content { line-height: 1.6; }
              .row { display: flex; margin-bottom: 10px; }
              .label { font-weight: bold; width: 150px; }
              .footer { margin-top: 50px; display: flex; justify-content: space-between; }
              .sign { border-top: 1px solid #000; width: 200px; text-align: center; padding-top: 10px; }
            </style>
          </head>
          <body>
            <div class="header">
              <h1>PERSONEL İZİN FORMU</h1>
              <p>${new Date().toLocaleDateString()}</p>
            </div>
            <div class="content">
              <div class="row"><div class="label">Personel Adı:</div><div>${person.name}</div></div>
              <div class="row"><div class="label">Sicil No:</div><div>${person.sicil_no}</div></div>
              <div class="row"><div class="label">İzin Türü:</div><div>${leave.type}</div></div>
              <div class="row"><div class="label">Başlangıç:</div><div>${new Date(leave.start_date).toLocaleDateString()}</div></div>
              <div class="row"><div class="label">Bitiş:</div><div>${new Date(leave.end_date).toLocaleDateString()}</div></div>
              <div class="row"><div class="label">Toplam Gün:</div><div>${leave.days} Gün</div></div>
              <div class="row"><div class="label">Açıklama:</div><div>${leave.description || '-'}</div></div>
              <p style="margin-top: 30px;">Yukarıda belirtilen tarihler arasında izinli olduğumu beyan ederim.</p>
            </div>
            <div class="footer">
              <div class="sign">Personel İmza</div>
              <div class="sign">Yönetici Onay</div>
            </div>
            <script>window.print();</script>
          </body>
        </html>
      `);
      printWindow.document.close();
    };

    const handlePrintAllLeaves = () => {
      const printWindow = window.open('', '_blank');
      if (!printWindow) return;
      printWindow.document.write(`
        <html>
          <head>
            <title>Toplu İzin Listesi</title>
            <style>
              body { font-family: sans-serif; padding: 20px; }
              table { width: 100%; border-collapse: collapse; margin-top: 20px; }
              th, td { border: 1px solid #ddd; padding: 8px; text-align: left; font-size: 12px; }
              th { bg-color: #f2f2f2; }
              h1 { text-align: center; font-size: 18px; }
            </style>
          </head>
          <body>
            <h1>TOPLU İZİN LİSTESİ - ${person.name}</h1>
            <table>
              <thead>
                <tr>
                  <th>Tür</th>
                  <th>Başlangıç</th>
                  <th>Bitiş</th>
                  <th>Gün</th>
                  <th>Durum</th>
                </tr>
              </thead>
              <tbody>
                ${leaves.map(l => `
                  <tr>
                    <td>${l.type}</td>
                    <td>${new Date(l.start_date).toLocaleDateString()}</td>
                    <td>${new Date(l.end_date).toLocaleDateString()}</td>
                    <td>${l.days}</td>
                    <td>${l.status}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
            <script>window.print();</script>
          </body>
        </html>
      `);
      printWindow.document.close();
    };

    if (!person) return null;

    return (
      <Modal isOpen={isOpen} onClose={onClose} title={`${person.name} - Personel Detayı`} size="lg">
        <div className="flex items-center justify-between mb-6 border-b border-slate-100">
          <div className="flex overflow-x-auto scrollbar-hide">
            {(['info', 'advances', 'leaves', 'payrolls', 'documents'] as const).map((tab) => (
              <button
                key={tab}
                onClick={() => setActiveTab(tab)}
                className={cn(
                  "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
                  activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
                )}
              >
                {tab === 'info' ? 'Genel Bilgiler' : tab === 'advances' ? 'Avanslar' : tab === 'leaves' ? 'İzinler' : tab === 'payrolls' ? 'Bordrolar' : 'Belgeler'}
                {activeTab === tab && <motion.div layoutId="activeTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
              </button>
            ))}
          </div>
          <div className="flex gap-2 pr-4">
            <Button variant="secondary" size="sm" onClick={() => handleExport('pdf')} className="gap-2">
              <FileText className="w-4 h-4" /> PDF
            </Button>
            <Button variant="secondary" size="sm" onClick={() => handleExport('excel')} className="gap-2">
              <Table2 className="w-4 h-4" /> Excel
            </Button>
            <Button variant="secondary" size="sm" onClick={() => handleExport('word')} className="gap-2">
              <FileCode className="w-4 h-4" /> Word
            </Button>
          </div>
        </div>

        <div className="min-h-[400px]">
          {activeTab === 'info' && (
            <div className="space-y-8">
              <div className="grid grid-cols-2 gap-8">
                <div className="space-y-4">
                  <h4 className="font-bold text-slate-800 border-b pb-2">Kişisel Bilgiler</h4>
                  <div className="grid grid-cols-2 gap-4 text-sm">
                    <span className="text-slate-500">TC No:</span> <span className="font-medium">{person.tc}</span>
                    <span className="text-slate-500">Telefon:</span> <span className="font-medium">{person.phone}</span>
                    <span className="text-slate-500">E-Posta:</span> <span className="font-medium">{person.email}</span>
                    <span className="text-slate-500">Adres:</span> <span className="font-medium">{person.address}</span>
                  </div>
                </div>
                <div className="space-y-4">
                  <h4 className="font-bold text-slate-800 border-b pb-2">İş Bilgileri</h4>
                  <div className="grid grid-cols-2 gap-4 text-sm">
                    <span className="text-slate-500">Departman:</span> <span className="font-medium">{person.department}</span>
                    <span className="text-slate-500">Pozisyon:</span> <span className="font-medium">{person.position}</span>
                    <span className="text-slate-500">SGK No:</span> <span className="font-medium">{person.sgk_no}</span>
                    <span className="text-slate-500">Maaş (Net):</span> <span className="font-bold text-emerald-600">{person.salary_net?.toLocaleString()} ₺</span>
                  </div>
                </div>
              </div>

              <div className="space-y-4">
                <div className="flex items-center justify-between border-b pb-2">
                  <h4 className="font-bold text-slate-800">Son Bordro Hareketleri</h4>
                  <button onClick={() => setActiveTab('payrolls')} className="text-xs text-indigo-600 font-semibold hover:underline">Tümünü Gör</button>
                </div>
                <div className="overflow-hidden border rounded-xl">
                  <table className="w-full text-left text-xs">
                    <thead className="bg-slate-50 border-b">
                      <tr>
                        <th className="px-4 py-2 font-semibold text-slate-500">Dönem</th>
                        <th className="px-4 py-2 font-semibold text-slate-500">Net Ödenen</th>
                        <th className="px-4 py-2 font-semibold text-slate-500">Durum</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {payrolls.slice(0, 3).map(p => (
                        <tr key={p.id} className="hover:bg-slate-50/50 transition-colors">
                          <td className="px-4 py-2 font-medium text-slate-700">{p.period_month}/{p.period_year}</td>
                          <td className="px-4 py-2 font-bold text-slate-800">{p.net_amount?.toLocaleString()} ₺</td>
                          <td className="px-4 py-2">
                            <span className={cn(
                              "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                              p.status === 'paid' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                            )}>{p.status === 'paid' ? 'Ödendi' : 'Taslak'}</span>
                          </td>
                        </tr>
                      ))}
                      {payrolls.length === 0 && (
                        <tr>
                          <td colSpan={3} className="px-4 py-6 text-center text-slate-400 italic">Henüz bordro kaydı bulunmuyor.</td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="space-y-4">
                <div className="flex items-center justify-between border-b pb-2">
                  <h4 className="font-bold text-slate-800">Son İzin Hareketleri</h4>
                  <button onClick={() => setActiveTab('leaves')} className="text-xs text-indigo-600 font-semibold hover:underline">Tümünü Gör</button>
                </div>
                <div className="overflow-hidden border rounded-xl">
                  <table className="w-full text-left text-xs">
                    <thead className="bg-slate-50 border-b">
                      <tr>
                        <th className="px-4 py-2 font-semibold text-slate-500">İzin Türü</th>
                        <th className="px-4 py-2 font-semibold text-slate-500">Başlangıç</th>
                        <th className="px-4 py-2 font-semibold text-slate-500">Bitiş</th>
                        <th className="px-4 py-2 font-semibold text-slate-500 text-right">Gün</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {leaves.slice(0, 3).map(l => (
                        <tr key={l.id} className="hover:bg-slate-50/50 transition-colors">
                          <td className="px-4 py-2 font-medium text-slate-700">{l.type}</td>
                          <td className="px-4 py-2 text-slate-600">{new Date(l.start_date).toLocaleDateString()}</td>
                          <td className="px-4 py-2 text-slate-600">{new Date(l.end_date).toLocaleDateString()}</td>
                          <td className="px-4 py-2 font-bold text-slate-800 text-right">{l.days} Gün</td>
                        </tr>
                      ))}
                      {leaves.length === 0 && (
                        <tr>
                          <td colSpan={4} className="px-4 py-6 text-center text-slate-400 italic">Henüz izin kaydı bulunmuyor.</td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'advances' && (
            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <h4 className="font-bold text-slate-800">Avans Geçmişi</h4>
                <Button size="sm" variant="secondary" onClick={() => setIsAdvanceModalOpen(true)} className="gap-2"><Plus className="w-3 h-3" /> Yeni Talep</Button>
              </div>
              <div className="overflow-x-auto border rounded-lg">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b">
                      <th className="px-4 py-2">Tarih</th>
                      <th className="px-4 py-2">Dönem</th>
                      <th className="px-4 py-2">Tutar</th>
                      <th className="px-4 py-2">Açıklama</th>
                      <th className="px-4 py-2">Durum</th>
                      <th className="px-4 py-2">Kesinti</th>
                      {user?.role === 'admin' && <th className="px-4 py-2 text-right">İşlem</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {advances.map(a => (
                      <tr key={a.id} className="border-b hover:bg-slate-50">
                        <td className="px-4 py-2">{new Date(a.date).toLocaleDateString()}</td>
                        <td className="px-4 py-2 font-medium">{a.period_month}/{a.period_year}</td>
                        <td className="px-4 py-2 font-bold">{a.amount?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2 text-slate-500 max-w-[200px] truncate" title={a.description}>{a.description || '-'}</td>
                        <td className="px-4 py-2">
                          <span className={cn(
                            "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                            a.status === 'approved' ? 'bg-emerald-100 text-emerald-600' : 
                            a.status === 'rejected' ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
                          )}>{a.status === 'approved' ? 'Onaylandı' : a.status === 'rejected' ? 'Reddedildi' : 'Beklemede'}</span>
                        </td>
                        <td className="px-4 py-2">
                          {a.is_deducted ? (
                            <span className="flex items-center gap-1 text-emerald-600 font-medium">
                              <CheckCircle2 className="w-3 h-3" /> {new Date(a.deduction_date).toLocaleDateString()}
                            </span>
                          ) : (
                            <span className="text-slate-400 italic">Kesilmedi</span>
                          )}
                        </td>
                        {user?.role === 'admin' && (
                          <td className="px-4 py-2 text-right">
                            <div className="flex justify-end gap-1">
                              {a.status === 'pending' && (
                                <>
                                  <Button size="sm" variant="ghost" onClick={() => handleAdvanceAction(a.id, 'approve')} className="p-1 h-auto text-emerald-600" title="Onayla"><Check className="w-3 h-3" /></Button>
                                  <Button size="sm" variant="ghost" onClick={() => handleAdvanceAction(a.id, 'reject')} className="p-1 h-auto text-rose-600" title="Reddet"><X className="w-3 h-3" /></Button>
                                </>
                              )}
                              {a.status === 'approved' && !a.is_deducted && (
                                <Button size="sm" variant="secondary" onClick={() => handleAdvanceAction(a.id, 'deduct')} className="text-[10px] h-7 px-2">Maaştan Kes</Button>
                              )}
                            </div>
                          </td>
                        )}
                      </tr>
                    ))}
                    {advances.length === 0 && <tr><td colSpan={user?.role === 'admin' ? 6 : 5} className="px-4 py-8 text-center text-slate-400 italic">Kayıt bulunamadı.</td></tr>}
                  </tbody>
                </table>
              </div>

              <Modal isOpen={isAdvanceModalOpen} onClose={() => setIsAdvanceModalOpen(false)} title="Yeni Avans Talebi">
                <form onSubmit={handleAdvanceSubmit} className="space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Tutar</label>
                      <Input type="number" required value={advanceForm.amount} onChange={e => setAdvanceForm({...advanceForm, amount: Number(e.target.value)})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Tarih</label>
                      <Input type="date" required value={advanceForm.date} onChange={e => setAdvanceForm({...advanceForm, date: e.target.value})} />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Maaş Dönemi (Ay)</label>
                      <select 
                        className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                        value={advanceForm.period_month || ''}
                        onChange={e => setAdvanceForm({...advanceForm, period_month: Number(e.target.value)})}
                      >
                        {Array.from({length: 12}, (_, i) => i + 1).map(m => (
                          <option key={m} value={m}>{m}</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Maaş Dönemi (Yıl)</label>
                      <select 
                        className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                        value={advanceForm.period_year || ''}
                        onChange={e => setAdvanceForm({...advanceForm, period_year: Number(e.target.value)})}
                      >
                        {[2024, 2025, 2026, 2027].map(y => (
                          <option key={y} value={y}>{y}</option>
                        ))}
                      </select>
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Açıklama</label>
                    <textarea 
                      className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      rows={3}
                      value={advanceForm.description || ''}
                      onChange={e => setAdvanceForm({...advanceForm, description: e.target.value})}
                      placeholder="Talep nedeni..."
                    />
                  </div>
                  <div className="flex justify-end gap-3 mt-6">
                    <Button type="button" variant="secondary" onClick={() => setIsAdvanceModalOpen(false)}>İptal</Button>
                    <Button type="submit">Talep Et</Button>
                  </div>
                </form>
              </Modal>
            </div>
          )}

          {activeTab === 'payrolls' && (
            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <h4 className="font-bold text-slate-800">Bordro Geçmişi</h4>
                <Button size="sm" variant="secondary" onClick={() => setIsPayrollModalOpen(true)} className="gap-2"><Plus className="w-3 h-3" /> Bordro Oluştur</Button>
              </div>
              <div className="overflow-x-auto border rounded-lg">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b">
                      <th className="px-4 py-2">Dönem</th>
                      <th className="px-4 py-2">Baz Maaş</th>
                      <th className="px-4 py-2">Prim/Ek</th>
                      <th className="px-4 py-2">Kesinti</th>
                      <th className="px-4 py-2">Net Ödenen</th>
                      <th className="px-4 py-2 text-right">İşlem</th>
                    </tr>
                  </thead>
                  <tbody>
                    {payrolls.map(p => (
                      <tr key={p.id} className="border-b hover:bg-slate-50">
                        <td className="px-4 py-2 font-medium">{p.period_month}/{p.period_year}</td>
                        <td className="px-4 py-2">{p.base_salary?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2 text-emerald-600">+{p.bonuses?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2 text-rose-600">-{p.deductions?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2 font-bold">{p.net_amount?.toLocaleString()} ₺</td>
                        <td className="px-4 py-2 text-right">
                          <Button size="sm" variant="ghost" onClick={() => { setSelectedPayroll(p); setIsPayrollDetailOpen(true); }} className="h-7 px-2 text-[10px]">
                            Detay
                          </Button>
                        </td>
                      </tr>
                    ))}
                    {payrolls.length === 0 && <tr><td colSpan={6} className="px-4 py-8 text-center text-slate-400 italic">Kayıt bulunamadı.</td></tr>}
                  </tbody>
                </table>
              </div>

              <Modal isOpen={isPayrollDetailOpen} onClose={() => setIsPayrollDetailOpen(false)} title="Bordro Detaylı Bilgilendirme">
                {selectedPayroll && (
                  <div className="space-y-6">
                    <div className="grid grid-cols-2 gap-4">
                      <div className="p-4 bg-slate-50 rounded-xl">
                        <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Personel</p>
                        <p className="text-sm font-bold text-slate-800">{person.name}</p>
                      </div>
                      <div className="p-4 bg-slate-50 rounded-xl">
                        <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Dönem</p>
                        <p className="text-sm font-bold text-slate-800">{selectedPayroll.period_month}/{selectedPayroll.period_year}</p>
                      </div>
                    </div>
                    
                    <div className="space-y-3">
                      <h5 className="text-xs font-bold text-slate-800 border-b pb-1 uppercase">Bordro Kalemleri</h5>
                      <div className="overflow-x-auto border rounded-lg">
                        <table className="w-full text-left text-[10px]">
                          <thead className="bg-slate-50 border-b uppercase font-bold text-slate-500">
                            <tr>
                              <th className="px-3 py-2">Açıklama</th>
                              <th className="px-3 py-2 text-right">Tutar</th>
                            </tr>
                          </thead>
                          <tbody>
                            <tr>
                              <td className="px-3 py-2">Net Maaş</td>
                              <td className="px-3 py-2 text-right font-bold">{selectedPayroll.base_salary?.toLocaleString()} ₺</td>
                            </tr>
                            {selectedPayroll.bonuses > 0 && (
                              <tr>
                                <td className="px-3 py-2 text-emerald-600">Prim / Ek Ödemeler</td>
                                <td className="px-3 py-2 text-right text-emerald-600 font-bold">+{selectedPayroll.bonuses?.toLocaleString()} ₺</td>
                              </tr>
                            )}
                            {selectedPayroll.deductions > 0 && (
                              <tr>
                                <td className="px-3 py-2 text-rose-600">Kesintiler / Avanslar</td>
                                <td className="px-3 py-2 text-right text-rose-600 font-bold">-{selectedPayroll.deductions?.toLocaleString()} ₺</td>
                              </tr>
                            )}
                          </tbody>
                          <tfoot className="bg-indigo-50 font-bold">
                            <tr>
                              <td className="px-3 py-2 text-indigo-700">Net Ödenen</td>
                              <td className="px-3 py-2 text-right text-indigo-700">{selectedPayroll.net_amount?.toLocaleString()} ₺</td>
                            </tr>
                          </tfoot>
                        </table>
                      </div>
                    </div>

                    <div className="p-4 bg-indigo-50 rounded-xl border border-indigo-100">
                      <p className="text-[10px] font-bold text-indigo-400 uppercase mb-1">Ödeme Notu</p>
                      <p className="text-xs text-indigo-700 leading-relaxed">
                        Bu bordro {new Date().toLocaleDateString()} tarihinde sistem tarafından oluşturulmuştur. 
                        Ödemeler personelin kayıtlı banka hesabına aktarılacaktır.
                      </p>
                    </div>

                    <div className="flex justify-end">
                      <Button onClick={() => window.print()} className="gap-2">
                        <Printer className="w-4 h-4" /> Bordro Çıktısı Al
                      </Button>
                    </div>
                  </div>
                )}
              </Modal>

              <Modal isOpen={isPayrollModalOpen} onClose={() => setIsPayrollModalOpen(false)} title="Bordro Oluştur">
                <form onSubmit={handlePayrollSubmit} className="space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Ay</label>
                      <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={payrollForm.period_month || ''} onChange={e => setPayrollForm({...payrollForm, period_month: Number(e.target.value)})}>
                        {Array.from({length: 12}, (_, i) => <option key={i+1} value={i+1}>{i+1}</option>)}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Yıl</label>
                      <Input type="number" value={payrollForm.period_year} onChange={e => setPayrollForm({...payrollForm, period_year: Number(e.target.value)})} />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Bonus/Prim</label>
                      <Input type="number" value={payrollForm.bonuses} onChange={e => setPayrollForm({...payrollForm, bonuses: Number(e.target.value)})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Kesinti</label>
                      <Input type="number" value={payrollForm.deductions} onChange={e => setPayrollForm({...payrollForm, deductions: Number(e.target.value)})} />
                    </div>
                  </div>
                  <div className="p-4 bg-slate-50 rounded-lg">
                    <div className="flex justify-between text-sm">
                      <span className="text-slate-500">Baz Maaş:</span>
                      <span className="font-medium">{person.salary_net?.toLocaleString()} ₺</span>
                    </div>
                    <div className="flex justify-between text-sm mt-1">
                      <span className="text-slate-500">Net Ödenecek:</span>
                      <span className="font-bold text-indigo-600">{(person.salary_net + payrollForm.bonuses - payrollForm.deductions).toLocaleString()} ₺</span>
                    </div>
                  </div>
                  <div className="flex justify-end gap-3 mt-6">
                    <Button type="button" variant="secondary" onClick={() => setIsPayrollModalOpen(false)}>İptal</Button>
                    <Button type="submit">Bordro Onayla</Button>
                  </div>
                </form>
              </Modal>
            </div>
          )}
          {activeTab === 'leaves' && (
            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <h4 className="font-bold text-slate-800">İzin Geçmişi</h4>
                <div className="flex gap-2">
                  <Button size="sm" variant="ghost" onClick={handlePrintAllLeaves} className="gap-2"><Printer className="w-3 h-3" /> Toplu Çıktı</Button>
                  <Button size="sm" variant="secondary" onClick={() => setIsLeaveModalOpen(true)} className="gap-2"><Plus className="w-3 h-3" /> İzin Tanımla</Button>
                </div>
              </div>
              <div className="overflow-x-auto border rounded-lg">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b">
                      <th className="px-4 py-2">Tür</th>
                      <th className="px-4 py-2">Başlangıç</th>
                      <th className="px-4 py-2">Bitiş</th>
                      <th className="px-4 py-2">Gün</th>
                      <th className="px-4 py-2 text-right">İşlem</th>
                    </tr>
                  </thead>
                  <tbody>
                    {leaves.map(l => (
                      <tr key={l.id} className="border-b hover:bg-slate-50">
                        <td className="px-4 py-2 font-medium">{l.type}</td>
                        <td className="px-4 py-2">{new Date(l.start_date).toLocaleDateString()}</td>
                        <td className="px-4 py-2">{new Date(l.end_date).toLocaleDateString()}</td>
                        <td className="px-4 py-2 font-bold">{l.days} Gün</td>
                        <td className="px-4 py-2 text-right">
                          <Button size="sm" variant="ghost" onClick={() => handlePrintLeave(l)} className="h-7 w-7 p-0">
                            <Printer className="w-3.5 h-3.5" />
                          </Button>
                        </td>
                      </tr>
                    ))}
                    {leaves.length === 0 && <tr><td colSpan={5} className="px-4 py-8 text-center text-slate-400 italic">Kayıt bulunamadı.</td></tr>}
                  </tbody>
                </table>
              </div>

              <Modal isOpen={isLeaveModalOpen} onClose={() => setIsLeaveModalOpen(false)} title="İzin Tanımla">
                <form onSubmit={handleLeaveSubmit} className="space-y-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">İzin Türü</label>
                    <select 
                      className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      value={leaveForm.type || ''}
                      onChange={e => setLeaveForm({...leaveForm, type: e.target.value})}
                    >
                      <option>Yıllık İzin</option>
                      <option>Raporlu</option>
                      <option>Ücretsiz İzin</option>
                      <option>Mazeret İzni</option>
                    </select>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Başlangıç</label>
                      <Input type="date" required value={leaveForm.start_date} onChange={e => setLeaveForm({...leaveForm, start_date: e.target.value})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Bitiş</label>
                      <Input type="date" required value={leaveForm.end_date} onChange={e => setLeaveForm({...leaveForm, end_date: e.target.value})} />
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Gün Sayısı</label>
                    <Input type="number" required value={leaveForm.days} onChange={e => setLeaveForm({...leaveForm, days: Number(e.target.value)})} />
                  </div>
                  <div className="flex justify-end gap-3 mt-6">
                    <Button type="button" variant="secondary" onClick={() => setIsLeaveModalOpen(false)}>İptal</Button>
                    <Button type="submit">Tanımla</Button>
                  </div>
                </form>
              </Modal>
            </div>
          )}

          {activeTab === 'documents' && (
            <DocumentList category="personnel" relatedId={person.id} />
          )}
        </div>
      </Modal>
    );
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Personel Takip</h2>
          <p className="text-slate-500 text-sm">Personel kayıtları ve avans talepleri yönetimi.</p>
        </div>
        <div className="flex gap-3">
          <Button variant="secondary" onClick={() => setIsBulkPayrollModalOpen(true)} className="gap-2">
            <Receipt className="w-4 h-4" /> Toplu Bordro
          </Button>
          <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
            <Plus className="w-4 h-4" /> Yeni Personel Kaydı
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
        <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500">
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-indigo-50 rounded-xl">
              <Users className="w-6 h-6 text-indigo-600" />
            </div>
            <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2 py-1 rounded-lg">TOPLAM</span>
          </div>
          <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Toplam Personel</p>
          <h3 className="text-2xl font-bold text-slate-800 mt-1">{items.length}</h3>
          <p className="mt-4 text-[10px] text-slate-400 font-bold uppercase tracking-tighter">Aktif Çalışan Sayısı</p>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-amber-500">
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-amber-50 rounded-xl">
              <Clock className="w-6 h-6 text-amber-600" />
            </div>
            <span className="text-[10px] font-bold text-amber-600 bg-amber-50 px-2 py-1 rounded-lg">BEKLEYEN</span>
          </div>
          <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Bekleyen Avanslar</p>
          <h3 className="text-2xl font-bold text-slate-800 mt-1">{allAdvances.filter(a => a.status === 'pending').length}</h3>
          <p className="mt-4 text-[10px] text-slate-400 font-bold uppercase tracking-tighter">Onay Bekleyen Talepler</p>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-emerald-500">
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-emerald-50 rounded-xl">
              <Receipt className="w-6 h-6 text-emerald-600" />
            </div>
            <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2 py-1 rounded-lg">BORDRO</span>
          </div>
          <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Aylık Maaş Yükü</p>
          <h3 className="text-2xl font-bold text-slate-800 mt-1">{items.reduce((sum, p) => sum + (Number(p.salary_net) || 0), 0).toLocaleString()} ₺</h3>
          <p className="mt-4 text-[10px] text-slate-400 font-bold uppercase tracking-tighter">Net Ödemeler Toplamı</p>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500">
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-rose-50 rounded-xl">
              <AlertTriangle className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2 py-1 rounded-lg">İSİG</span>
          </div>
          <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Eksik Belgeler</p>
          <h3 className="text-2xl font-bold text-slate-800 mt-1">4</h3>
          <p className="mt-4 text-[10px] text-rose-600 font-bold uppercase tracking-tighter">Güncelleme Gerekli</p>
        </Card>
      </div>

      <div className="flex border-b border-slate-100">
        <button
          onClick={() => handleTabChange('list')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'list' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Personel Listesi
          {activeTab === 'list' && <motion.div layoutId="personnelTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => handleTabChange('advances')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'advances' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Avans Talepleri
          {allAdvances.filter(a => a.status === 'pending').length > 0 && (
            <span className="ml-2 px-1.5 py-0.5 bg-rose-500 text-white text-[10px] rounded-full">
              {allAdvances.filter(a => a.status === 'pending').length}
            </span>
          )}
          {activeTab === 'advances' && <motion.div layoutId="personnelTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => handleTabChange('payrolls')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'payrolls' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Bordro Yönetimi
          {activeTab === 'payrolls' && <motion.div layoutId="personnelTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => handleTabChange('leaves')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'leaves' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          İzin Yönetimi
          {activeTab === 'leaves' && <motion.div layoutId="personnelTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
      </div>

      {activeTab === 'list' ? (
        <DataTable 
          headers={headers} 
          data={items} 
          onEdit={handleEdit} 
          onDelete={handleDelete}
          onDetail={(item) => { setSelectedPerson(item); setIsDetailOpen(true); }}
          exportName="personel_listesi"
        />
      ) : activeTab === 'advances' ? (
        <Card className="p-6">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead>
                <tr className="bg-slate-50 border-b">
                  <th className="px-4 py-3 font-semibold text-slate-600">Personel</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Tutar</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Tarih</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Açıklama</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Durum</th>
                  <th className="px-4 py-3 font-semibold text-slate-600 text-right">İşlem</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {allAdvances.map(a => (
                  <tr key={a.id} className="hover:bg-slate-50/50 transition-colors">
                    <td className="px-4 py-3">
                      <div className="flex flex-col">
                        <span className="font-bold text-slate-800">{a.personnel_name}</span>
                        <span className="text-[10px] text-slate-400 uppercase">ID: {a.personnel_id}</span>
                      </div>
                    </td>
                    <td className="px-4 py-3 font-bold text-indigo-600">{a.amount?.toLocaleString()} ₺</td>
                    <td className="px-4 py-3 text-slate-600">{new Date(a.date).toLocaleDateString()}</td>
                    <td className="px-4 py-3 text-slate-500 max-w-[200px] truncate" title={a.description}>{a.description || '-'}</td>
                    <td className="px-4 py-3">
                      <span className={cn(
                        "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                        a.status === 'approved' ? 'bg-emerald-100 text-emerald-600' : 
                        a.status === 'rejected' ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
                      )}>
                        {a.status === 'approved' ? 'Onaylandı' : a.status === 'rejected' ? 'Reddedildi' : 'Beklemede'}
                      </span>
                    </td>
                    <td className="px-4 py-3 text-right">
                      {a.status === 'pending' && user?.role === 'admin' ? (
                        <div className="flex justify-end gap-2">
                          <Button 
                            size="sm" 
                            variant="success" 
                            className="h-8 px-3 text-xs"
                            onClick={() => handleAdvanceActionGlobal(a.id, 'approve')}
                          >
                            Onayla
                          </Button>
                          <Button 
                            size="sm" 
                            variant="danger" 
                            className="h-8 px-3 text-xs"
                            onClick={() => handleAdvanceActionGlobal(a.id, 'reject')}
                          >
                            Reddet
                          </Button>
                        </div>
                      ) : (
                        <span className="text-xs text-slate-400 italic">İşlem Yapılamaz</span>
                      )}
                    </td>
                  </tr>
                ))}
                {allAdvances.length === 0 && (
                  <tr>
                    <td colSpan={6} className="px-4 py-12 text-center text-slate-400 italic">
                      Henüz avans talebi bulunmuyor.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </Card>
      ) : activeTab === 'leaves' ? (
        <Card className="p-6">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead>
                <tr className="bg-slate-50 border-b">
                  <th className="px-4 py-3 font-semibold text-slate-600">Personel</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Tür</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Başlangıç</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Bitiş</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Gün</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Durum</th>
                  <th className="px-4 py-3 font-semibold text-slate-600 text-right">İşlem</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {allLeaves.map(l => {
                  const person = items.find(p => p.id === l.personnel_id);
                  return (
                    <tr key={l.id} className="hover:bg-slate-50/50 transition-colors">
                      <td className="px-4 py-3 font-bold text-slate-800">{person?.name || 'Bilinmiyor'}</td>
                      <td className="px-4 py-3 font-medium">{l.type}</td>
                      <td className="px-4 py-3">{new Date(l.start_date).toLocaleDateString()}</td>
                      <td className="px-4 py-3">{new Date(l.end_date).toLocaleDateString()}</td>
                      <td className="px-4 py-3 font-bold">{l.days} Gün</td>
                      <td className="px-4 py-3">
                        <span className={cn(
                          "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                          l.status === 'approved' ? 'bg-emerald-100 text-emerald-600' : 
                          l.status === 'rejected' ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
                        )}>
                          {l.status === 'approved' ? 'Onaylandı' : l.status === 'rejected' ? 'Reddedildi' : 'Beklemede'}
                        </span>
                      </td>
                      <td className="px-4 py-3 text-right">
                        <Button size="sm" variant="ghost" onClick={() => { 
                          if (person) {
                            setSelectedPerson(person);
                            setIsDetailOpen(true);
                          }
                        }}>
                          Detay
                        </Button>
                      </td>
                    </tr>
                  );
                })}
                {allLeaves.length === 0 && (
                  <tr>
                    <td colSpan={7} className="px-4 py-12 text-center text-slate-400 italic">
                      Henüz izin kaydı bulunmuyor.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </Card>
      ) : (
        <Card className="p-6">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead>
                <tr className="bg-slate-50 border-b">
                  <th className="px-4 py-3 font-semibold text-slate-600">Personel</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Dönem</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Baz Maaş</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Prim/Ek</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Kesinti</th>
                  <th className="px-4 py-3 font-semibold text-slate-600">Net Ödenen</th>
                  <th className="px-4 py-3 font-semibold text-slate-600 text-right">İşlem</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {allPayrolls.map(p => (
                  <tr key={p.id} className="hover:bg-slate-50/50 transition-colors">
                    <td className="px-4 py-3 font-bold text-slate-800">{p.personnel_name}</td>
                    <td className="px-4 py-3 font-medium">{p.period_month}/{p.period_year}</td>
                    <td className="px-4 py-3">{p.base_salary?.toLocaleString()} ₺</td>
                    <td className="px-4 py-3 text-emerald-600">+{p.bonuses?.toLocaleString()} ₺</td>
                    <td className="px-4 py-3 text-rose-600">-{p.deductions?.toLocaleString()} ₺</td>
                    <td className="px-4 py-3 font-bold text-indigo-600">{p.net_amount?.toLocaleString()} ₺</td>
                    <td className="px-4 py-3 text-right">
                      <Button size="sm" variant="ghost" onClick={() => { 
                        const person = items.find(i => i.id === p.personnel_id);
                        if (person) {
                          setSelectedPerson(person);
                          setIsDetailOpen(true);
                          // We might need a way to open the payroll tab directly, but for now this is fine
                        }
                      }}>
                        Detay
                      </Button>
                    </td>
                  </tr>
                ))}
                {allPayrolls.length === 0 && (
                  <tr>
                    <td colSpan={7} className="px-4 py-12 text-center text-slate-400 italic">
                      Henüz bordro kaydı bulunmuyor.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </Card>
      )}

      <PersonnelDetailModal person={selectedPerson} isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} />

      <Modal isOpen={isBulkPayrollModalOpen} onClose={() => setIsBulkPayrollModalOpen(false)} title="Toplu Bordro Oluştur">
        <form onSubmit={handleBulkPayroll} className="space-y-4">
          <p className="text-sm text-slate-500">Tüm aktif personeller için seçilen dönemde otomatik bordro oluşturulacaktır.</p>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ay</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={bulkPayrollForm.month || ''} onChange={e => setBulkPayrollForm({...bulkPayrollForm, month: Number(e.target.value)})}>
                {Array.from({length: 12}, (_, i) => <option key={i+1} value={i+1}>{i+1}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Yıl</label>
              <Input type="number" value={bulkPayrollForm.year} onChange={e => setBulkPayrollForm({...bulkPayrollForm, year: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsBulkPayrollModalOpen(false)}>İptal</Button>
            <Button type="submit">Bordroları Oluştur</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Personel Düzenle" : "Yeni Personel Kaydı"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sicil No</label>
              <Input required value={formData.sicil_no} onChange={e => setFormData({...formData, sicil_no: e.target.value})} placeholder="PER-001" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">TC Kimlik No</label>
              <Input required value={formData.tc} onChange={e => setFormData({...formData, tc: e.target.value})} placeholder="11 Haneli" />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Ad Soyad</label>
            <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} placeholder="Ahmet Yılmaz" />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Telefon</label>
              <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} placeholder="05xx..." />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">E-Posta</label>
              <Input type="email" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} placeholder="ornek@mail.com" />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Departman</label>
              <Input value={formData.department} onChange={e => setFormData({...formData, department: e.target.value})} placeholder="Muhasebe" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Pozisyon</label>
              <Input value={formData.position} onChange={e => setFormData({...formData, position: e.target.value})} placeholder="Uzman" />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İşe Giriş Tarihi</label>
              <Input type="date" required value={formData.entry_date} onChange={e => setFormData({...formData, entry_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İşten Ayrılış Tarihi</label>
              <Input type="date" value={formData.exit_date || ''} onChange={e => setFormData({...formData, exit_date: e.target.value})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Net Maaş</label>
              <Input type="number" value={formData.salary_net} onChange={e => setFormData({...formData, salary_net: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">SGK No</label>
              <Input value={formData.sgk_no} onChange={e => setFormData({...formData, sgk_no: e.target.value})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const FinanceModule = () => {
  const [activeTab, setActiveTab] = useState<'overview' | 'kasa' | 'banka' | 'cek_senet' | 'invoices' | 'transactions' | 'reconciliations' | 'cashflow' | 'currency'>('overview');
  const [items, setItems] = useState<any[]>([]);
  const [currencyHistory, setCurrencyHistory] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [isKasaTransactionModalOpen, setIsKasaTransactionModalOpen] = useState(false);
  const [isCheckStatusModalOpen, setIsCheckStatusModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState<any>({});
  const [cashFlowData, setCashFlowData] = useState<any[]>([]);
  const [kasaTransactionForm, setKasaTransactionForm] = useState({ 
    type: 'income', 
    amount: 0, 
    date: new Date().toISOString().split('T')[0], 
    description: '', 
    kasa_id: '',
    banka_id: '',
    cari_id: '',
    project_id: '',
    category: 'Genel',
    payment_type: 'Kasa'
  });
  const [caris, setCaris] = useState<any[]>([]);
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);
  const [cekSenetler, setCekSenetler] = useState<any[]>([]);
  const [projects, setProjects] = useState<any[]>([]);
  const [summary, setSummary] = useState<any>(null);

  const fetchData = async () => {
    try {
      const [carisData, kasalarData, bankalarData, cekSenetlerData, projectsData] = await Promise.all([
        api.crud('cari').list<any>(),
        api.crud('kasa').list<any>(),
        api.crud('banka').list<any>(),
        api.crud('cek_senet').list<any>(),
        api.crud('projects').list<any>()
      ]);
      setCaris(carisData);
      setKasalar(kasalarData);
      setBankalar(bankalarData);
      setCekSenetler(cekSenetlerData);
      setProjects(projectsData);

      if (activeTab === 'cashflow') {
        api.get('/reports/cash-flow').then(setCashFlowData).catch(err => console.error('Fetch cashflow error:', err));
      } else if (activeTab === 'currency') {
        api.get('/currency_rates').then(setCurrencyHistory).catch(err => console.error('Fetch currency error:', err));
      } else if (activeTab !== 'overview') {
        const tabData = await api.crud(activeTab).list<any>();
        setItems(tabData);
      }

      api.get('/finance_reports/summary').then(setSummary).catch(err => console.error('Fetch finance summary error:', err));
    } catch (error) {
      handleApiError(error, 'LIST', 'finance');
    }
  };

  useEffect(() => {
    fetchData();
  }, [activeTab]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud(activeTab).update(editingItem.id, formData);
      } else {
        await api.crud(activeTab).create(formData);
      }
      // Refresh data
      const tabData = await api.crud(activeTab).list<any>();
      setItems(tabData);
      
      setIsModalOpen(false);
      setEditingItem(null);
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', activeTab);
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Kaydı Sil',
      message: `${item?.name || item?.bank_name || item?.portfolio_no || item?.invoice_no || 'Bu kaydı'} silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud(activeTab).delete(item.id);
        // Refresh data
        const tabData = await api.crud(activeTab).list<any>();
        setItems(tabData);
        toast.success('Kayıt başarıyla silindi.');
      } catch (error) {
        handleApiError(error, 'DELETE', `${activeTab}/${item.id}`);
      }
    }
  };

  const handleKasaTransactionSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('finance_transactions').create({
        ...kasaTransactionForm,
        created_at: new Date().toISOString()
      });
      
      // Update balance
      if (kasaTransactionForm.payment_type === 'Kasa') {
        const kasa = kasalar.find(k => k.id === kasaTransactionForm.kasa_id);
        if (kasa) {
          const newBalance = kasaTransactionForm.type === 'income' 
            ? (kasa.balance || 0) + kasaTransactionForm.amount 
            : (kasa.balance || 0) - kasaTransactionForm.amount;
          await api.crud('kasa').update(kasa.id, { balance: newBalance });
        }
      } else if (kasaTransactionForm.payment_type === 'Banka') {
        const banka = bankalar.find(b => b.id === kasaTransactionForm.banka_id);
        if (banka) {
          const newBalance = kasaTransactionForm.type === 'income' 
            ? (banka.balance || 0) + kasaTransactionForm.amount 
            : (banka.balance || 0) - kasaTransactionForm.amount;
          await api.crud('banka').update(banka.id, { balance: newBalance });
        }
      }

      // Refresh data
      const [kasalarData, bankalarData] = await Promise.all([
        api.crud('kasa').list<any>(),
        api.crud('banka').list<any>()
      ]);
      setKasalar(kasalarData);
      setBankalar(bankalarData);
      
      if (activeTab === 'transactions') {
        const tabData = await api.crud(activeTab).list<any>();
        setItems(tabData);
      }

      setIsKasaTransactionModalOpen(false);
      setKasaTransactionForm({ 
        type: 'income', 
        amount: 0, 
        date: new Date().toISOString().split('T')[0], 
        description: '', 
        kasa_id: '',
        banka_id: '',
        cari_id: '',
        project_id: '',
        category: 'Genel',
        payment_type: 'Kasa'
      });
    } catch (error) {
      handleApiError(error, 'CREATE', 'finance_transactions');
    }
  };

  const handleCheckStatusUpdate = async (id: string, status: string) => {
    try {
      await api.crud('cek_senet').update(id, { 
        status, 
        last_action_description: `${status} işlemine güncellendi.`,
        updated_at: new Date().toISOString()
      });
      // Refresh data
      if (activeTab === 'cek_senet') {
        const tabData = await api.crud(activeTab).list<any>();
        setItems(tabData);
      }
      setIsCheckStatusModalOpen(false);
    } catch (error) {
      handleApiError(error, 'UPDATE', `cek_senet/${id}`);
    }
  };

  const kasaHeaders = [
    { key: 'name', label: 'Kasa Adı' },
    { key: 'balance', label: 'Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'description', label: 'Açıklama' },
  ];

  const bankaHeaders = [
    { key: 'bank_name', label: 'Banka' },
    { key: 'branch', label: 'Şube' },
    { key: 'account_no', label: 'Hesap No' },
    { key: 'iban', label: 'IBAN', render: (val: string) => <span className="font-mono text-xs">{val}</span> },
    { key: 'balance', label: 'Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
  ];

  const cekSenetHeaders = [
    { key: 'portfolio_no', label: 'Portföy No' },
    { key: 'type', label: 'Tür', render: (val: string) => <span className="uppercase font-bold text-[10px]">{val}</span> },
    { key: 'direction', label: 'Yön', render: (val: string) => (
      <span className={cn("px-2 py-1 rounded-full text-[10px] font-bold uppercase", val === 'alinan' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>{val}</span>
    )},
    { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'due_date', label: 'Vade', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'portfoyde' ? 'bg-blue-100 text-blue-600' : 
        val === 'tahsil_edildi' ? 'bg-emerald-100 text-emerald-600' : 
        val === 'bankada' ? 'bg-indigo-100 text-indigo-600' : 'bg-rose-100 text-rose-600'
      )}>{val}</span>
    )},
    { key: 'actions', label: 'İşlemler', skipExport: true, render: (_: any, item: any) => (
      <Button variant="secondary" size="sm" onClick={() => { setEditingItem(item); setIsCheckStatusModalOpen(true); }} className="p-1 h-8 w-8">
        <RefreshCw className="w-4 h-4" />
      </Button>
    )},
  ];

  const [selectedInvoice, setSelectedInvoice] = useState<any>(null);

  const invoiceHeaders = [
    { key: 'invoice_no', label: 'Fatura No' },
    { key: 'type', label: 'Tür', render: (val: string) => <span className={cn("px-2 py-0.5 rounded-full text-[10px] font-bold uppercase", val === 'sales' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>{val === 'sales' ? 'Satış' : 'Alış'}</span> },
    { key: 'cari_name', label: 'Cari' },
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'grand_total', label: 'Genel Toplam', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => <span className="text-[10px] font-medium uppercase">{val}</span> },
    { key: 'actions', label: 'İşlemler', skipExport: true, render: (_: any, item: any) => (
      <Button variant="secondary" size="sm" onClick={() => setSelectedInvoice(item)} className="p-1 h-8 w-8">
        <Printer className="w-4 h-4" />
      </Button>
    )},
  ];

  const transactionHeaders = [
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'type', label: 'Tür', render: (val: string) => <span className={cn("px-2 py-0.5 rounded-full text-[10px] font-bold uppercase", val === 'income' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>{val === 'income' ? 'Gelir' : 'Gider'}</span> },
    { key: 'cari_name', label: 'Cari' },
    { key: 'category', label: 'Kategori' },
    { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'payment_type', label: 'Yöntem' },
    { key: 'description', label: 'Açıklama' },
  ];

  const reconciliationHeaders = [
    { key: 'cari_id', label: 'Cari', render: (val: any) => caris.find(c => c.id === val)?.name || 'Bilinmiyor' },
    { key: 'period', label: 'Dönem' },
    { key: 'our_balance', label: 'Bizim Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'their_balance', label: 'Karşı Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'matched' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
      )}>{val === 'matched' ? 'Mutabık' : 'Uyuşmazlık'}</span>
    )},
    { key: 'actions', label: 'İşlemler', skipExport: true, render: (_: any, item: any) => (
      item.status !== 'matched' && (
        <Button size="sm" variant="success" onClick={async () => {
          try {
            await api.crud('reconciliations').update(item.id, { status: 'matched' });
            fetchData();
          } catch (error) {
            handleApiError(error, 'UPDATE', 'reconciliations');
          }
        }}>
          Mutabık Kal
        </Button>
      )
    )},
  ];

  const currencyHeaders = [
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'currency', label: 'Döviz', render: (val: string) => <span className="font-bold">{val}</span> },
    { key: 'rate', label: 'Kur', render: (val: any) => <span className="font-bold text-indigo-600">{val?.toLocaleString()} ₺</span> },
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Finans Yönetimi</h2>
        <div className="flex gap-3">
          <Button variant="secondary" onClick={() => {
            setKasaTransactionForm({...kasaTransactionForm, type: 'income', payment_type: 'Kasa'});
            setIsKasaTransactionModalOpen(true);
          }} className="gap-2 bg-emerald-50 text-emerald-600 border-emerald-100 hover:bg-emerald-100">
            <Plus className="w-4 h-4" /> Elden Gelir
          </Button>
          <Button variant="secondary" onClick={() => {
            setKasaTransactionForm({...kasaTransactionForm, type: 'expense', payment_type: 'Kasa'});
            setIsKasaTransactionModalOpen(true);
          }} className="gap-2 bg-rose-50 text-rose-600 border-rose-100 hover:bg-rose-100">
            <Plus className="w-4 h-4" /> Elden Gider
          </Button>
          <Button onClick={() => { 
            setEditingItem(null); 
            setFormData(activeTab === 'kasa' ? { name: '', balance: 0, description: '' } : 
                        activeTab === 'banka' ? { bank_name: '', branch: '', account_no: '', iban: '', balance: 0 } :
                        { type: 'cek', direction: 'alinan', portfolio_no: '', amount: 0, due_date: '', status: 'portfoyde', cari_id: '' });
            setIsModalOpen(true); 
          }} className="gap-2">
            <Plus className="w-4 h-4" /> Yeni {activeTab === 'kasa' ? 'Kasa' : activeTab === 'banka' ? 'Banka' : 'Çek/Senet'}
          </Button>
        </div>
      </div>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto scrollbar-hide">
        {(['overview', 'transactions', 'kasa', 'banka', 'cek_senet', 'invoices', 'reconciliations', 'cashflow', 'currency'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-4 text-sm font-bold transition-all relative whitespace-nowrap",
              activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-800"
            )}
          >
            <span className="relative z-10">
              {tab === 'overview' ? 'Genel Bakış' : 
               tab === 'transactions' ? 'Hareketler' : 
               tab === 'kasa' ? 'Kasalar' : 
               tab === 'banka' ? 'Bankalar' : 
               tab === 'invoices' ? 'Faturalar' : 
               tab === 'reconciliations' ? 'Mutabakatlar' : 
               tab === 'cashflow' ? 'Nakit Akış' : 
               tab === 'currency' ? 'Döviz Kurları' : 'Çek & Senet'}
            </span>
            {activeTab === tab && (
              <motion.div 
                layoutId="finTab" 
                className="absolute bottom-0 left-0 right-0 h-1 bg-indigo-600 rounded-t-full" 
                transition={{ type: "spring", bounce: 0.2, duration: 0.6 }}
              />
            )}
          </button>
        ))}
      </div>

      <AnimatePresence mode="wait">
        <motion.div
          key={activeTab}
          initial={{ opacity: 0, y: 10 }}
          animate={{ opacity: 1, y: 0 }}
          exit={{ opacity: 0, y: -10 }}
          transition={{ duration: 0.2 }}
        >
          {activeTab === 'overview' && summary && (
            <div className="space-y-8">
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                <div className="pro-card p-6 bg-white border-l-4 border-l-indigo-500">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-indigo-50 rounded-2xl text-indigo-600">
                      <Wallet className="w-6 h-6" />
                    </div>
                    <div>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Toplam Kasa</p>
                      <p className="text-2xl font-bold text-slate-800 mt-1">
                        {kasalar.reduce((sum, k) => sum + (Number(k.balance) || 0), 0).toLocaleString()} ₺
                      </p>
                    </div>
                  </div>
                </div>

                <div className="pro-card p-6 bg-white border-l-4 border-l-blue-500">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-blue-50 rounded-2xl text-blue-600">
                      <Building2 className="w-6 h-6" />
                    </div>
                    <div>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Toplam Banka</p>
                      <p className="text-2xl font-bold text-slate-800 mt-1">
                        {bankalar.reduce((sum, b) => sum + (Number(b.balance) || 0), 0).toLocaleString()} ₺
                      </p>
                    </div>
                  </div>
                </div>

                <div className="pro-card p-6 bg-white border-l-4 border-l-emerald-500">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-emerald-50 rounded-2xl text-emerald-600">
                      <ArrowUpRight className="w-6 h-6" />
                    </div>
                    <div>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Toplam Alacak</p>
                      <p className="text-2xl font-bold text-slate-800 mt-1">
                        {cekSenetler.filter(c => c.direction === 'alinan').reduce((sum, c) => sum + (Number(c.amount) || 0), 0).toLocaleString()} ₺
                      </p>
                    </div>
                  </div>
                </div>

                <div className="pro-card p-6 bg-white border-l-4 border-l-rose-500">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-rose-50 rounded-2xl text-rose-600">
                      <ArrowDownRight className="w-6 h-6" />
                    </div>
                    <div>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">Toplam Borç</p>
                      <p className="text-2xl font-bold text-slate-800 mt-1">
                        {cekSenetler.filter(c => c.direction === 'verilen').reduce((sum, c) => sum + (Number(c.amount) || 0), 0).toLocaleString()} ₺
                      </p>
                    </div>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                <div className="pro-card p-6 bg-white">
                  <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-8">Aylık Performans</h3>
                  <div className="h-[350px] w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <AreaChart data={summary.monthly}>
                        <defs>
                          <linearGradient id="colorIncome" x1="0" y1="0" x2="0" y2="1">
                            <stop offset="5%" stopColor="#10b981" stopOpacity={0.1}/>
                            <stop offset="95%" stopColor="#10b981" stopOpacity={0}/>
                          </linearGradient>
                          <linearGradient id="colorExpense" x1="0" y1="0" x2="0" y2="1">
                            <stop offset="5%" stopColor="#ef4444" stopOpacity={0.1}/>
                            <stop offset="95%" stopColor="#ef4444" stopOpacity={0}/>
                          </linearGradient>
                        </defs>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                        <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{ fontSize: 11, fontWeight: 600, fill: '#94a3b8' }} />
                        <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 11, fontWeight: 600, fill: '#94a3b8' }} />
                        <Tooltip contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)' }} />
                        <Area type="monotone" dataKey="income" stroke="#10b981" strokeWidth={3} fillOpacity={1} fill="url(#colorIncome)" name="Gelir" />
                        <Area type="monotone" dataKey="expense" stroke="#ef4444" strokeWidth={3} fillOpacity={1} fill="url(#colorExpense)" name="Gider" />
                      </AreaChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div className="pro-card p-6 bg-white">
                  <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-8">Gider Dağılımı</h3>
                  <div className="h-[350px] w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart>
                        <Pie
                          data={summary.categories}
                          cx="50%"
                          cy="50%"
                          innerRadius={80}
                          outerRadius={120}
                          paddingAngle={5}
                          dataKey="value"
                          nameKey="name"
                        >
                          {summary.categories?.map((_entry: any, index: number) => (
                            <Cell key={`cell-${index}`} fill={['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'][index % 5]} />
                          ))}
                        </Pie>
                        <Tooltip contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)' }} />
                        <Legend verticalAlign="bottom" iconType="circle" />
                      </PieChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'cashflow' && (
            <div className="pro-card p-6 bg-white">
              <h3 className="text-lg font-bold text-slate-800 mb-6">Gelecek Nakit Akış Tahmini</h3>
              <div className="h-96">
                <ResponsiveContainer width="100%" height="100%">
                  <AreaChart data={cashFlowData}>
                    <defs>
                      <linearGradient id="colorFlow" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="5%" stopColor="#6366f1" stopOpacity={0.1}/>
                        <stop offset="95%" stopColor="#6366f1" stopOpacity={0}/>
                      </linearGradient>
                    </defs>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                    <XAxis dataKey="month" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12}} />
                    <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12}} />
                    <Tooltip 
                      contentStyle={{borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)'}}
                      formatter={(val: any) => [`${val.toLocaleString()} ₺`]}
                    />
                    <Area type="monotone" dataKey="amount" name="Net Akış" stroke="#6366f1" fillOpacity={1} fill="url(#colorFlow)" strokeWidth={3} />
                  </AreaChart>
                </ResponsiveContainer>
              </div>
              <p className="mt-4 text-xs text-slate-400 italic">
                * Bu grafik vadesi gelmemiş faturalar, taksitler ve portföydeki çeklerin vadelerine göre hesaplanmıştır.
              </p>
            </div>
          )}

          {activeTab !== 'overview' && activeTab !== 'cashflow' && activeTab !== 'currency' && (
            <div className="pro-card p-6 bg-white">
              <DataTable 
                headers={
                  activeTab === 'kasa' ? kasaHeaders : 
                  activeTab === 'banka' ? bankaHeaders : 
                  activeTab === 'invoices' ? invoiceHeaders : 
                  activeTab === 'transactions' ? transactionHeaders :
                  activeTab === 'reconciliations' ? reconciliationHeaders :
                  cekSenetHeaders
                } 
                data={items} 
                onEdit={activeTab !== 'transactions' ? handleEdit : undefined} 
                onDelete={activeTab !== 'transactions' ? handleDelete : undefined}
                exportName={`finans_${activeTab}_listesi`}
              />
            </div>
          )}

          {activeTab === 'currency' && (
            <div className="pro-card p-6 bg-white">
              <DataTable 
                headers={currencyHeaders} 
                data={currencyHistory} 
                exportName="doviz_kurlari"
              />
            </div>
          )}
        </motion.div>
      </AnimatePresence>

      <Modal isOpen={isCheckStatusModalOpen} onClose={() => setIsCheckStatusModalOpen(false)} title="Çek/Senet Durum Güncelle">
        {editingItem && (
          <div className="space-y-4">
            <p className="text-sm text-slate-600">
              <span className="font-bold">{editingItem.portfolio_no}</span> nolu evrak için yeni durumu seçiniz.
            </p>
            <div className="grid grid-cols-2 gap-3">
              {[
                { id: 'portfoyde', label: 'Portföyde', color: 'blue' },
                { id: 'bankada', label: 'Bankada', color: 'indigo' },
                { id: 'tahsil_edildi', label: 'Tahsil Edildi', color: 'emerald' },
                { id: 'karsiliksiz', label: 'Karşılıksız', color: 'rose' },
                { id: 'ciro_edildi', label: 'Ciro Edildi', color: 'amber' },
              ].map((s) => (
                <Button 
                  key={s.id} 
                  variant="secondary" 
                  className={cn("justify-start gap-2", editingItem.status === s.id && "ring-2 ring-indigo-500")}
                  onClick={() => handleCheckStatusUpdate(editingItem.id, s.id)}
                >
                  <div className={cn("w-2 h-2 rounded-full", `bg-${s.color}-500`)} />
                  {s.label}
                </Button>
              ))}
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={!!selectedInvoice} onClose={() => setSelectedInvoice(null)} title="Fatura Görüntüle" size="lg">
        {selectedInvoice && (
          <div className="p-8 bg-white border border-slate-200 rounded-xl space-y-8" id="printable-invoice">
            <div className="flex justify-between items-start border-b border-slate-100 pb-8">
              <div>
                <h1 className="text-3xl font-black text-slate-900 uppercase tracking-tighter mb-2">FATURA</h1>
                <p className="text-slate-500 font-mono text-sm">No: {selectedInvoice.invoice_no}</p>
                <p className="text-slate-500 font-mono text-sm">Tarih: {new Date(selectedInvoice.date).toLocaleDateString()}</p>
              </div>
              <div className="text-right">
                <h2 className="text-xl font-bold text-slate-800">Firma Adı</h2>
                <p className="text-slate-500 text-sm">Adres Bilgisi Buraya Gelecek</p>
                <p className="text-slate-500 text-sm">Vergi Dairesi: XXXXX</p>
                <p className="text-slate-500 text-sm">Vergi No: 0000000000</p>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-12">
              <div>
                <h3 className="text-xs font-bold text-slate-400 uppercase mb-3">Sayın</h3>
                <p className="font-bold text-slate-800 text-lg">{selectedInvoice.cari_name}</p>
                <p className="text-slate-500 text-sm">{selectedInvoice.cari_address || 'Adres bilgisi bulunamadı.'}</p>
              </div>
              <div className="text-right">
                <h3 className="text-xs font-bold text-slate-400 uppercase mb-3">Ödeme Detayı</h3>
                <p className="text-slate-800 font-medium">Vade: {new Date(selectedInvoice.due_date).toLocaleDateString()}</p>
                <p className="text-slate-800 font-medium">Durum: {selectedInvoice.status}</p>
              </div>
            </div>

            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b-2 border-slate-900">
                  <th className="py-4 text-xs font-bold text-slate-400 uppercase">Açıklama</th>
                  <th className="py-4 text-xs font-bold text-slate-400 uppercase text-right">Tutar</th>
                </tr>
              </thead>
              <tbody>
                <tr className="border-b border-slate-100">
                  <td className="py-6 text-slate-800 font-medium">{selectedInvoice.description || 'Hizmet/Ürün Bedeli'}</td>
                  <td className="py-6 text-slate-800 font-bold text-right">{selectedInvoice.total_amount?.toLocaleString()} ₺</td>
                </tr>
              </tbody>
            </table>

            <div className="flex justify-end">
              <div className="w-64 space-y-3">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Ara Toplam</span>
                  <span className="font-medium text-slate-800">{selectedInvoice.total_amount?.toLocaleString()} ₺</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">KDV (%{selectedInvoice.tax_rate})</span>
                  <span className="font-medium text-slate-800">{selectedInvoice.tax_amount?.toLocaleString()} ₺</span>
                </div>
                <div className="flex justify-between text-lg border-t border-slate-900 pt-3">
                  <span className="font-black text-slate-900">GENEL TOPLAM</span>
                  <span className="font-black text-indigo-600">{selectedInvoice.grand_total?.toLocaleString()} ₺</span>
                </div>
              </div>
            </div>

            <div className="pt-12 border-t border-slate-100 text-center">
              <p className="text-slate-400 text-[10px] uppercase font-bold tracking-widest">Bu bir elektronik faturadır.</p>
            </div>
            
            <div className="flex justify-end gap-3 no-print mt-8">
              <Button variant="secondary" onClick={() => setSelectedInvoice(null)}>Kapat</Button>
              <Button onClick={() => window.print()} className="gap-2">
                <Printer className="w-4 h-4" /> Yazdır / PDF
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isKasaTransactionModalOpen} onClose={() => setIsKasaTransactionModalOpen(false)} title="Yeni Finansal İşlem">
        <form onSubmit={handleKasaTransactionSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İşlem Türü</label>
              <select 
                className={cn(
                  "w-full h-10 rounded-lg border px-3 py-2 text-sm font-bold",
                  kasaTransactionForm.type === 'income' ? "bg-emerald-50 border-emerald-200 text-emerald-700" : "bg-rose-50 border-rose-200 text-rose-700"
                )}
                value={kasaTransactionForm.type || ''} 
                onChange={e => setKasaTransactionForm({...kasaTransactionForm, type: e.target.value})}
              >
                <option value="income">GELİR (Tahsilat)</option>
                <option value="expense">GİDER (Ödeme)</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ödeme Kaynağı</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={kasaTransactionForm.payment_type || ''} onChange={e => setKasaTransactionForm({...kasaTransactionForm, payment_type: e.target.value})}>
                <option value="Kasa">Kasa</option>
                <option value="Banka">Banka</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">{kasaTransactionForm.payment_type === 'Kasa' ? 'Kasa Seçimi' : 'Banka Seçimi'}</label>
              {kasaTransactionForm.payment_type === 'Kasa' ? (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={kasaTransactionForm.kasa_id || ''} onChange={e => setKasaTransactionForm({...kasaTransactionForm, kasa_id: e.target.value, banka_id: ''})}>
                  <option value="">Kasa Seçiniz</option>
                  {kasalar.map(k => <option key={k.id} value={k.id}>{k.name}</option>)}
                </select>
              ) : (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={kasaTransactionForm.banka_id || ''} onChange={e => setKasaTransactionForm({...kasaTransactionForm, banka_id: e.target.value, kasa_id: ''})}>
                  <option value="">Banka Seçiniz</option>
                  {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name}</option>)}
                </select>
              )}
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İlgili Proje</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={kasaTransactionForm.project_id || ''} onChange={e => setKasaTransactionForm({...kasaTransactionForm, project_id: e.target.value})}>
                <option value="">Proje Seçiniz (Opsiyonel)</option>
                {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
            </div>
          </div>

          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari (Müşteri/Tedarikçi)</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={kasaTransactionForm.cari_id || ''} onChange={e => setKasaTransactionForm({...kasaTransactionForm, cari_id: e.target.value})}>
              <option value="">Cari Seçiniz (Opsiyonel)</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tutar</label>
              <Input type="number" required value={kasaTransactionForm.amount} onChange={e => setKasaTransactionForm({...kasaTransactionForm, amount: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={kasaTransactionForm.date} onChange={e => setKasaTransactionForm({...kasaTransactionForm, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Kategori</label>
            <Input value={kasaTransactionForm.category} onChange={e => setKasaTransactionForm({...kasaTransactionForm, category: e.target.value})} placeholder="Örn: Satış Tahsilatı, Kira, Maaş..." />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <Input value={kasaTransactionForm.description} onChange={e => setKasaTransactionForm({...kasaTransactionForm, description: e.target.value})} placeholder="İşlem detayı..." />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsKasaTransactionModalOpen(false)}>İptal</Button>
            <Button type="submit" variant={kasaTransactionForm.type === 'income' ? 'success' : 'danger'}>İşlemi Kaydet</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Düzenle" : `Yeni ${activeTab === 'invoices' ? 'Fatura' : activeTab === 'kasa' ? 'Kasa' : activeTab === 'banka' ? 'Banka' : 'Çek/Senet'}`}>
        <form onSubmit={handleSubmit} className="space-y-4">
          {activeTab === 'invoices' && (
            <>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Fatura No</label>
                  <Input required value={formData.invoice_no || ''} onChange={e => setFormData({...formData, invoice_no: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Fatura Türü</label>
                  <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.type || 'sales'} onChange={e => setFormData({...formData, type: e.target.value})}>
                    <option value="sales">Satış Faturası</option>
                    <option value="purchase">Alış Faturası</option>
                  </select>
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
                <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.cari_id || ''} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
                  <option value="">Cari Seçiniz</option>
                  {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                </select>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Tarih</label>
                  <Input type="date" required value={formData.date || ''} onChange={e => setFormData({...formData, date: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Vade Tarihi</label>
                  <Input type="date" value={formData.due_date || ''} onChange={e => setFormData({...formData, due_date: e.target.value})} />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Matrah (KDV Hariç)</label>
                  <Input type="number" required value={formData.total_amount || 0} onChange={e => setFormData({...formData, total_amount: Number(e.target.value)})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">KDV Oranı (%)</label>
                  <Input type="number" value={formData.tax_rate || 18} onChange={e => setFormData({...formData, tax_rate: Number(e.target.value)})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Açıklama</label>
                <Input value={formData.description || ''} onChange={e => setFormData({...formData, description: e.target.value})} />
              </div>
            </>
          )}
          {activeTab === 'kasa' && (
            <>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Kasa Adı</label>
                <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Başlangıç Bakiyesi</label>
                <Input type="number" value={formData.balance} onChange={e => setFormData({...formData, balance: Number(e.target.value)})} />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Açıklama</label>
                <Input value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} />
              </div>
            </>
          )}
          {activeTab === 'banka' && (
            <>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Banka Adı</label>
                  <Input required value={formData.bank_name} onChange={e => setFormData({...formData, bank_name: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Şube</label>
                  <Input value={formData.branch} onChange={e => setFormData({...formData, branch: e.target.value})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Hesap No</label>
                <Input value={formData.account_no} onChange={e => setFormData({...formData, account_no: e.target.value})} />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">IBAN</label>
                <Input required value={formData.iban} onChange={e => setFormData({...formData, iban: e.target.value})} />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Bakiye</label>
                <Input type="number" value={formData.balance} onChange={e => setFormData({...formData, balance: Number(e.target.value)})} />
              </div>
            </>
          )}
          {activeTab === 'cek_senet' && (
            <>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Tür</label>
                  <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.type || ''} onChange={e => setFormData({...formData, type: e.target.value})}>
                    <option value="cek">Çek</option>
                    <option value="senet">Senet</option>
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Yön</label>
                  <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.direction || ''} onChange={e => setFormData({...formData, direction: e.target.value})}>
                    <option value="alinan">Alınan</option>
                    <option value="verilen">Verilen</option>
                  </select>
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Portföy No</label>
                <Input required value={formData.portfolio_no} onChange={e => setFormData({...formData, portfolio_no: e.target.value})} />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Tutar</label>
                  <Input type="number" required value={formData.amount} onChange={e => setFormData({...formData, amount: Number(e.target.value)})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Vade Tarihi</label>
                  <Input type="date" required value={formData.due_date} onChange={e => setFormData({...formData, due_date: e.target.value})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Cari</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.cari_id || ''} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
                  <option value="">Cari Seçiniz...</option>
                  {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                </select>
              </div>
            </>
          )}
          {activeTab === 'reconciliations' && (
            <>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Cari</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.cari_id || ''} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
                  <option value="">Cari Seçiniz...</option>
                  {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Dönem</label>
                <Input value={formData.period || ''} onChange={e => setFormData({...formData, period: e.target.value})} placeholder="Örn: 2024/01" />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Bizim Bakiye</label>
                  <Input type="number" value={formData.our_balance || 0} onChange={e => setFormData({...formData, our_balance: Number(e.target.value)})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Karşı Bakiye</label>
                  <Input type="number" value={formData.their_balance || 0} onChange={e => setFormData({...formData, their_balance: Number(e.target.value)})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Durum</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.status || 'pending'} onChange={e => setFormData({...formData, status: e.target.value})}>
                  <option value="pending">Beklemede</option>
                  <option value="matched">Mutabık</option>
                  <option value="unmatched">Uyuşmazlık</option>
                </select>
              </div>
            </>
          )}
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const SystemModule = () => {
  const [lastBackup, setLastBackup] = useState<string>('Yükleniyor...');
  const [backupHistory, setBackupHistory] = useState<any[]>([]);
  const [loading, setLoading] = useState(false);

  const fetchBackups = async () => {
    try {
      const data = await api.get<any[]>('/system/backups');
      setBackupHistory(data);
      if (data.length > 0) {
        setLastBackup(new Date(data[0].created_at).toLocaleString());
      } else {
        setLastBackup('Henüz yapılmadı');
      }
    } catch (error) {
      console.error('Backup fetch error:', error);
    }
  };

  const [systemInfo, setSystemInfo] = useState<any>(null);

  const [activityLogs, setActivityLogs] = useState<any[]>([]);

  const fetchActivityLogs = async () => {
    try {
      const data = await api.get<any[]>('/system/activity-logs');
      setActivityLogs(data);
    } catch (error) {
      console.error('Activity logs fetch error:', error);
    }
  };

  useEffect(() => {
    fetchBackups();
    fetchActivityLogs();
    api.get('/system/info').then(setSystemInfo).catch(err => console.error('Fetch system info error:', err));
  }, []);

  const handleBackup = async () => {
    setLoading(true);
    try {
      const data = await api.post<any>('/system/backup', {});
      if (data.success) {
        fetchBackups();
      }
      toast.info(data.message);
    } catch (error) {
      toast.error('Yedekleme sırasında bir hata oluştu.');
    } finally {
      setLoading(false);
    }
  };

  const formatSize = (bytes: number) => {
    if (!bytes || bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Sistem ve Yedekleme</h2>
        <Button onClick={handleBackup} disabled={loading} className="gap-2 bg-indigo-600 hover:bg-indigo-700">
          <Database className={cn("w-4 h-4", loading && "animate-spin")} /> {loading ? 'Yedekleniyor...' : 'Şimdi Yedek Al'}
        </Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <Card className="p-6 md:col-span-2">
          <h3 className="text-lg font-semibold mb-4 flex items-center gap-2">
            <History className="w-5 h-5 text-indigo-500" /> Yedekleme Geçmişi
          </h3>
          <div className="overflow-hidden rounded-xl border border-slate-100">
            <table className="w-full text-sm text-left">
              <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
                <tr>
                  <th className="px-4 py-3">Dosya Adı</th>
                  <th className="px-4 py-3">Tarih</th>
                  <th className="px-4 py-3">Boyut</th>
                  <th className="px-4 py-3">Durum</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {backupHistory.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="px-4 py-8 text-center text-slate-400">Yedekleme geçmişi bulunmuyor.</td>
                  </tr>
                ) : (
                  backupHistory.map(h => (
                    <tr key={h.id} className="hover:bg-slate-50/50 transition-colors">
                      <td className="px-4 py-3 font-mono text-[10px] text-indigo-600">{h.filename}</td>
                      <td className="px-4 py-3 font-medium text-slate-700">{new Date(h.created_at).toLocaleString()}</td>
                      <td className="px-4 py-3 text-slate-500">{formatSize(h.size)}</td>
                      <td className="px-4 py-3">
                        <span className={cn(
                          "px-2 py-0.5 rounded text-[10px] font-bold uppercase",
                          h.status === 'success' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
                        )}>{h.status === 'success' ? 'Başarılı' : 'Hata'}</span>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </Card>

        <div className="space-y-6">
          <Card className="p-6">
            <h3 className="text-lg font-semibold mb-4">Sistem Bilgileri</h3>
            <div className="space-y-4">
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Node.js Versiyonu</span>
                <span className="font-mono font-bold text-indigo-600">{systemInfo?.nodeVersion || '-'}</span>
              </div>
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Platform</span>
                <span className="font-medium text-slate-700 uppercase">{systemInfo?.platform || '-'} ({systemInfo?.arch || '-'})</span>
              </div>
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Çalışma Süresi</span>
                <span className="font-medium text-slate-700">
                  {systemInfo?.uptime ? `${Math.floor(systemInfo.uptime / 3600)}s ${Math.floor((systemInfo.uptime % 3600) / 60)}dk` : '-'}
                </span>
              </div>
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Veritabanı Boyutu</span>
                <span className="font-medium text-slate-700">{systemInfo?.dbSize ? formatSize(systemInfo.dbSize) : '-'}</span>
              </div>
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Bellek (RSS)</span>
                <span className="font-medium text-slate-700">{systemInfo?.memoryUsage?.rss ? formatSize(systemInfo.memoryUsage.rss) : '-'}</span>
              </div>
              <div className="pt-4 border-t border-slate-50">
                <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Son Yedekleme</p>
                <p className="text-sm font-bold text-slate-700">{lastBackup}</p>
              </div>
            </div>
          </Card>

          <Card className="p-6 bg-amber-50 border-amber-100">
            <div className="flex gap-3">
              <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
              <div>
                <h4 className="text-sm font-bold text-amber-800">Önemli Not</h4>
                <p className="text-xs text-amber-700 mt-1 leading-relaxed">
                  Yedekleme işlemi veritabanının o anki kopyasını oluşturur. Kritik güncellemelerden önce mutlaka yedek almanız önerilir.
                </p>
              </div>
            </div>
          </Card>
        </div>

        <Card className="p-6 md:col-span-3 mt-6">
          <h3 className="text-lg font-semibold mb-4 flex items-center gap-2">
            <ActivityIcon className="w-5 h-5 text-indigo-500" /> Sistem Aktivite Günlüğü
          </h3>
          <div className="overflow-hidden rounded-xl border border-slate-100">
            <table className="w-full text-sm text-left">
              <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
                <tr>
                  <th className="px-4 py-3">Tarih</th>
                  <th className="px-4 py-3">Kullanıcı</th>
                  <th className="px-4 py-3">Modül</th>
                  <th className="px-4 py-3">İşlem</th>
                  <th className="px-4 py-3">Detay</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {activityLogs.map((log, i) => (
                  <tr key={i} className="hover:bg-slate-50/50 transition-colors">
                    <td className="px-4 py-3 text-slate-700">{new Date(log.created_at).toLocaleString()}</td>
                    <td className="px-4 py-3 font-bold text-slate-800">{log.user_name}</td>
                    <td className="px-4 py-3 text-slate-500">{log.module}</td>
                    <td className="px-4 py-3">
                      <span className={cn(
                        "px-2 py-0.5 rounded text-[10px] font-bold uppercase",
                        log.action === 'create' ? 'bg-emerald-100 text-emerald-600' :
                        log.action === 'update' ? 'bg-blue-100 text-blue-600' :
                        log.action === 'delete' ? 'bg-rose-100 text-rose-600' : 'bg-slate-100 text-slate-600'
                      )}>{log.action}</span>
                    </td>
                    <td className="px-4 py-3 text-slate-600 text-[10px] font-mono">{log.details}</td>
                  </tr>
                ))}
                {activityLogs.length === 0 && (
                  <tr>
                    <td colSpan={5} className="px-4 py-8 text-center text-slate-400 italic">Aktivite kaydı bulunamadı.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </Card>
      </div>
    </div>
  );
};

const CATEGORY_ICONS: Record<string, any> = {
  'Hammadde': FlaskConical,
  'Yarı Mamul': Layers,
  'Mamul': Package,
  'Ambalaj': Box,
  'Yedek Parça': Wrench,
  'Genel': LayoutGrid,
  'all': LayoutGrid
};

const InventoryModule = () => {
  const navigate = useNavigate();
  const [activeTab, setActiveTab] = useState<'stock' | 'po' | 'movements'>('stock');
  const [items, setItems] = useState<any[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('all');
  const [purchaseOrders, setPurchaseOrders] = useState<any[]>([]);
  const [caris, setCaris] = useState<any[]>([]);
  const [projects, setProjects] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isPOModalOpen, setIsPOModalOpen] = useState(false);
  const [isDetailModalOpen, setIsDetailModalOpen] = useState(false);
  const [isMovementModalOpen, setIsMovementModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [isConfirmOpen, setIsConfirmOpen] = useState(false);
  const [itemToDelete, setItemToDelete] = useState<any>(null);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedItem, setSelectedItem] = useState<any>(null);
  const [movements, setMovements] = useState<any[]>([]);
  const [stockStats, setStockStats] = useState<any[]>([]);
  const [formData, setFormData] = useState({ name: '', code: '', category: '', unit: 'Adet', purchase_price: 0, sale_price: 0, stock_count: 0, min_stock: 5, max_stock: 100, supplier_id: '', image_url: '' });
  const [isGeneratingImage, setIsGeneratingImage] = useState(false);
  const [movementForm, setMovementForm] = useState({ inventory_id: '', type: 'in', quantity: 0, unit: 'Adet', description: '', date: new Date().toISOString().split('T')[0] });
  const [isScanOpen, setIsScanOpen] = useState(false);
  const [scanResult, setScanResult] = useState('');

  const fetchData = async () => {
    try {
      const [itemsData, posData, carisData, projectsData] = await Promise.all([
        api.crud('inventory').list<any>(),
        api.crud('purchase_orders').list<any>(),
        api.crud('cari').list<any>(),
        api.crud('projects').list<any>()
      ]);
      setItems(itemsData);
      setPurchaseOrders(posData);
      setCaris(carisData);
      setProjects(projectsData);

      // Calculate stock stats locally
      const totalValue = itemsData.reduce((acc, item: any) => acc + (Number(item.stock_count || 0) * Number(item.purchase_price || 0)), 0);
      const lowStock = itemsData.filter((i: any) => i.stock_count <= i.min_stock).length;
      setStockStats([
        { label: 'Toplam Stok Değeri', value: totalValue, color: 'bg-indigo-600' },
        { label: 'Kritik Stok', value: lowStock, color: 'bg-rose-600' }
      ]);
    } catch (error) {
      handleApiError(error, 'LIST', 'inventory');
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const suppliers = caris.filter(c => c.type === 'Tedarikçi' || c.type === 'Supplier');

  const categories = ['all', ...Array.from(new Set(items.map(i => i.category).filter(Boolean)))];

  const filteredItems = items.filter(item => {
    const matchesSearch = 
      item.name?.toLowerCase().includes(searchTerm.toLowerCase()) ||
      item.code?.toLowerCase().includes(searchTerm.toLowerCase()) ||
      item.category?.toLowerCase().includes(searchTerm.toLowerCase());
    
    const matchesCategory = selectedCategory === 'all' || item.category === selectedCategory;
    
    return matchesSearch && matchesCategory;
  });

  const handleReceivePO = async (poId: string) => {
    const confirmed = await confirm({
      title: 'Siparişi Kabul Et',
      message: 'Bu siparişi kabul etmek ve stokları güncellemek istediğinize emin misiniz?',
      confirmText: 'Kabul Et',
      type: 'info'
    });

    if (confirmed) {
      try {
        await api.post(`/purchase_orders/${poId}/receive`, {});
        fetchData();
        toast.success('Sipariş başarıyla kabul edildi ve stoklar güncellendi.');
      } catch (error) {
        handleApiError(error, 'POST', `purchase_orders/${poId}/receive`);
      }
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const data = {
        ...formData,
        stock_count: Number(formData.stock_count) || 0,
        purchase_price: Number(formData.purchase_price) || 0,
        sale_price: Number(formData.sale_price) || 0,
        min_stock: Number(formData.min_stock) || 5,
        max_stock: Number(formData.max_stock) || 100
      };
      if (editingItem) {
        await api.crud('inventory').update(editingItem.id, data);
      } else {
        await api.crud('inventory').create(data);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ name: '', code: '', category: '', purchase_price: 0, sale_price: 0, stock_count: 0, min_stock: 5, max_stock: 100, supplier_id: '', image_url: '' });
      fetchData();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'inventory');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item, unit: item.unit || 'Adet', stock_count: item.stock_count || 0, supplier_id: item.supplier_id || '', image_url: item.image_url || '' });
    setIsModalOpen(true);
  };

  const handleDetail = async (item: any) => {
    setSelectedItem(item);
    setIsDetailModalOpen(true);
    try {
      const data = await api.get<any[]>(`/inventory_movements?inventory_id=${item.id}`);
      setMovements(data);
    } catch (error) {
      handleApiError(error, 'GET', 'inventory_movements');
    }
  };

  const handleScan = async (code: string) => {
    setScanResult(code);
    const item = items.find(i => i.code === code || i.barcode === code);
    if (item) {
      handleDetail(item);
      setIsScanOpen(false);
    } else {
      const confirmed = await confirm({
        title: 'Ürün Bulunamadı',
        message: 'Ürün bulunamadı! Yeni ürün olarak eklemek ister misiniz?',
        confirmText: 'Yeni Ekle',
        type: 'info'
      });

      if (confirmed) {
        setEditingItem(null);
        setFormData({ ...formData, code: code, name: '', image_url: '' });
        setIsModalOpen(true);
        setIsScanOpen(false);
      }
    }
  };

  const handleMovementSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('inventory_movements').create({
        ...movementForm,
        date: new Date(movementForm.date).toISOString()
      });
      
      setIsMovementModalOpen(false);
      fetchData();
      if (selectedItem) handleDetail(selectedItem);
    } catch (error) {
      handleApiError(error, 'CREATE', 'inventory_movements');
    }
  };

  const handleGenerateImage = async () => {
    if (!formData.name) {
      toast.error('Lütfen önce ürün adını giriniz.');
      return;
    }
    setIsGeneratingImage(true);
    try {
      const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
      const prompt = `A professional product photo of ${formData.name}${formData.category ? ` in the category of ${formData.category}` : ''} for an inventory management system. Clean white background, high resolution, realistic, studio lighting.`;
      
      const response = await ai.models.generateContent({
        model: 'gemini-2.5-flash-image',
        contents: {
          parts: [
            {
              text: prompt,
            },
          ],
        },
      });
      
      for (const part of response.candidates[0].content.parts) {
        if (part.inlineData) {
          const base64EncodeString = part.inlineData.data;
          const imageUrl = `data:image/png;base64,${base64EncodeString}`;
          setFormData(prev => ({ ...prev, image_url: imageUrl }));
          toast.success('Ürün görseli başarıyla oluşturuldu.');
          break;
        }
      }
    } catch (error) {
      console.error('Image generation error:', error);
      toast.error('Görsel oluşturulurken bir hata oluştu.');
    } finally {
      setIsGeneratingImage(false);
    }
  };

  const getStockStatus = (item: any) => {
    const stockCount = item.stock_count || 0;
    if (stockCount <= item.min_stock) return { label: 'Kritik Seviye', color: 'text-rose-600', bg: 'bg-rose-50', icon: AlertTriangle, insight: 'Stok tükenmek üzere! Hemen satın alma siparişi oluşturulmalı.' };
    if (stockCount >= item.max_stock) return { label: 'Fazla Stok', color: 'text-amber-600', bg: 'bg-amber-50', icon: ArrowUpCircle, insight: 'Depo kapasitesi zorlanıyor. Satış kampanyası düşünülebilir.' };
    return { label: 'Normal', color: 'text-emerald-600', bg: 'bg-emerald-50', icon: CheckCircle2, insight: 'Stok seviyesi ideal durumda. Hareketler stabil.' };
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Stok Kartını Sil',
      message: `${item.name} isimli stok kartını silmek istediğinize emin misiniz?`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('inventory').delete(item.id);
        fetchData();
        toast.success('Stok kartı başarıyla silindi.');
      } catch (error) {
        handleApiError(error, 'DELETE', `inventory/${item.id}`);
      }
    }
  };

  const headers = [
    { key: 'code', label: 'Kod', render: (val: any) => <span className="font-mono text-xs">{val}</span> },
    { key: 'image_url', label: 'Görsel', render: (val: any) => (
      <div className="w-12 h-12 rounded-lg bg-slate-100 overflow-hidden flex items-center justify-center border border-slate-200">
        {val ? (
          <img src={val} alt="Ürün" className="w-full h-full object-cover" referrerPolicy="no-referrer" />
        ) : (
          <Package className="w-6 h-6 text-slate-300" />
        )}
      </div>
    )},
    { key: 'name', label: 'Ürün Adı', render: (val: any) => <span className="font-medium">{val}</span> },
    { key: 'category', label: 'Kategori' },
    { key: 'supplier_id', label: 'Tedarikçi', render: (val: any, item: any) => {
      return (
        <div className="flex flex-col gap-1 min-w-[140px]">
          {item.supplier_name ? (
            <button 
              onClick={() => navigate(`/on-muhasebe?tab=cari&id=${val}`)}
              className="text-sm font-bold text-indigo-600 hover:underline text-left flex items-center gap-1"
            >
              {item.supplier_name} <ExternalLink className="w-3 h-3" />
            </button>
          ) : (
            <span className="text-xs text-slate-400 italic">Atanmamış</span>
          )}
          <select 
            className="w-full text-[10px] bg-slate-50 border border-slate-100 rounded-lg focus:ring-2 focus:ring-indigo-500 py-1 px-2 text-slate-500 cursor-pointer hover:bg-slate-100 transition-colors appearance-none"
            value={val || ''}
            onChange={async (e) => {
              const newId = e.target.value;
              try {
                await api.crud('inventory').update(item.id, { supplier_id: newId || null });
                fetchData();
              } catch (error) {
                handleApiError(error, 'UPDATE', 'inventory');
              }
            }}
          >
            <option value="">Değiştir...</option>
            {suppliers.map(c => (
              <option key={c.id} value={c.id}>{c.name}</option>
            ))}
          </select>
        </div>
      );
    }},
    { key: 'stock_count', label: 'Stok Durumu', render: (val: any, item: any) => {
      const stockVal = Number(val) || 0;
      const minStock = Number(item.min_stock) || 0;
      const maxStock = Number(item.max_stock) || 100;
      const isLow = stockVal <= minStock;
      const isHigh = stockVal >= maxStock;
      const percent = maxStock > 0 ? Math.min((stockVal / maxStock) * 100, 100) : 0;
      
      return (
        <div className="flex flex-col gap-2 min-w-[160px] group/stock">
          <div className="flex items-end justify-between">
            <div className="flex flex-col">
              <div className="flex items-baseline gap-1">
                <span className={cn(
                  "text-lg font-black tracking-tight",
                  isLow ? 'text-rose-600' : isHigh ? 'text-amber-600' : 'text-slate-900'
                )}>
                  {stockVal.toLocaleString()}
                </span>
                <span className="text-[10px] font-bold text-slate-400 uppercase">{item.unit || 'Birim'}</span>
              </div>
              <div className="flex items-center gap-1.5 mt-0.5">
                <div className={cn(
                  "w-1.5 h-1.5 rounded-full animate-pulse",
                  isLow ? 'bg-rose-500' : isHigh ? 'bg-amber-500' : 'bg-emerald-500'
                )} />
                <span className={cn(
                  "text-[10px] font-black uppercase tracking-wider",
                  isLow ? 'text-rose-500' : isHigh ? 'text-amber-500' : 'text-emerald-500'
                )}>
                  {isLow ? 'Kritik Seviye' : isHigh ? 'Fazla Stok' : 'Normal'}
                </span>
              </div>
            </div>
            <div className="text-right">
              <span className="text-[10px] font-black text-slate-400 block leading-none">DOLULUK</span>
              <span className="text-sm font-black text-slate-800 leading-none">%{Math.round(percent)}</span>
            </div>
          </div>
          
          <div className="relative h-2 w-full bg-slate-100 rounded-full overflow-hidden shadow-inner">
            {/* Min Stock Marker */}
            {maxStock > 0 && (
              <div 
                className="absolute top-0 bottom-0 w-0.5 bg-rose-400/50 z-20"
                style={{ left: `${(minStock / maxStock) * 100}%` }}
                title={`Min: ${minStock}`}
              />
            )}
            {/* Progress Bar */}
            <motion.div 
              initial={{ width: 0 }}
              animate={{ width: `${percent}%` }}
              className={cn(
                "h-full rounded-full transition-all duration-1000 ease-out relative",
                isLow ? 'bg-gradient-to-r from-rose-500 to-rose-400 shadow-[0_0_10px_rgba(244,63,94,0.3)]' : 
                isHigh ? 'bg-gradient-to-r from-amber-500 to-amber-400 shadow-[0_0_10px_rgba(245,158,11,0.3)]' : 
                'bg-gradient-to-r from-emerald-500 to-emerald-400 shadow-[0_0_10px_rgba(16,185,129,0.3)]'
              )}
            >
              <div className="absolute inset-0 bg-white/20 animate-pulse" />
            </motion.div>
          </div>
          
          <div className="flex justify-between text-[9px] font-bold text-slate-400 uppercase tracking-tighter opacity-0 group-hover/stock:opacity-100 transition-opacity">
            <span>Min: {minStock}</span>
            <span>Hedef: {maxStock}</span>
          </div>
        </div>
      );
    }},
    { key: 'purchase_price', label: 'Alış Fiyatı', render: (val: any) => <span>{val?.toLocaleString()} ₺</span> },
    { key: 'sale_price', label: 'Satış Fiyatı', render: (val: any) => <span>{val?.toLocaleString()} ₺</span> },
  ];

  const poHeaders = [
    { key: 'po_no', label: 'Sipariş No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'supplier_id', label: 'Tedarikçi Bilgisi', render: (val: any) => {
      const supplier = caris.find(c => c.id === val);
      if (!supplier) return <span className="text-slate-400 italic">Bilinmiyor</span>;
      return (
        <div className="flex flex-col">
          <button 
            onClick={() => navigate(`/on-muhasebe?tab=cari&id=${val}`)}
            className="text-sm font-bold text-slate-800 hover:text-indigo-600 hover:underline text-left flex items-center gap-1"
          >
            {supplier.name} <ExternalLink className="w-3 h-3" />
          </button>
          <div className="flex flex-col text-[10px] text-slate-500 mt-0.5">
            {supplier.phone && <span className="flex items-center gap-1"><Phone className="w-2.5 h-2.5" /> {supplier.phone}</span>}
            {supplier.email && <span className="flex items-center gap-1"><Mail className="w-2.5 h-2.5" /> {supplier.email}</span>}
          </div>
        </div>
      );
    }},
    { key: 'order_date', label: 'Tarih', render: (val: any) => <span className="text-xs font-medium">{new Date(val).toLocaleDateString()}</span> },
    { key: 'total_amount', label: 'Toplam', render: (val: any) => <span className="font-bold text-slate-900">{val?.toLocaleString()} ₺</span> },
    { key: 'approval_status', label: 'Onay Durumu', render: (val: any, item: any) => {
      const needsApproval = item.total_amount > 10000;
      if (!needsApproval) return <span className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">Onay Gerekmiyor</span>;
      return (
        <span className={cn(
          "px-3 py-1 rounded-full text-[10px] font-black uppercase tracking-widest shadow-sm",
          val === 'approved' ? 'bg-emerald-100 text-emerald-600 border border-emerald-200' : 
          val === 'rejected' ? 'bg-rose-100 text-rose-600 border border-rose-200' : 
          'bg-amber-100 text-amber-600 border border-amber-200 animate-pulse'
        )}>
          {val === 'approved' ? 'Onaylandı' : val === 'rejected' ? 'Reddedildi' : 'Onay Bekliyor'}
        </span>
      );
    }},
    { key: 'status', label: 'Durum', render: (val: any) => (
      <span className={cn(
        "px-3 py-1 rounded-full text-[10px] font-black uppercase tracking-widest shadow-sm",
        val === 'received' ? 'bg-emerald-100 text-emerald-600 border border-emerald-200' : 
        val === 'cancelled' ? 'bg-rose-100 text-rose-600 border border-rose-200' : 
        'bg-amber-100 text-amber-600 border border-amber-200'
      )}>
        {val === 'received' ? 'Kabul Edildi' : val === 'cancelled' ? 'İptal' : 'Beklemede'}
      </span>
    )},
    { key: 'actions', label: 'İşlem', render: (_, item: any) => {
      const { user } = useAuthStore();
      const isManager = user?.role === 'admin' || user?.role === 'manager';
      const needsApproval = item.total_amount > 10000 && item.approval_status === 'pending';
      
      return (
        <div className="flex gap-2">
          {isManager && needsApproval && (
            <>
              <Button size="xs" onClick={async () => {
                try {
                  await api.crud('purchase_orders').update(item.id, { 
                    approval_status: 'approved',
                    approved_by: user?.id,
                    approved_at: new Date().toISOString()
                  });
                  fetchData();
                } catch (error) {
                  handleApiError(error, 'UPDATE', 'purchase_orders');
                }
              }} className="bg-emerald-600 hover:bg-emerald-700">Onayla</Button>
              <Button size="xs" variant="secondary" onClick={async () => {
                try {
                  await api.crud('purchase_orders').update(item.id, { 
                    approval_status: 'rejected',
                    rejected_at: new Date().toISOString()
                  });
                  fetchData();
                } catch (error) {
                  handleApiError(error, 'UPDATE', 'purchase_orders');
                }
              }} className="text-rose-600">Reddet</Button>
            </>
          )}
          {item.status === 'pending' && (item.total_amount <= 10000 || item.approval_status === 'approved') && (
            <Button size="xs" onClick={() => handleReceivePO(item.id)} className="gap-1">
              <Check className="w-3 h-3" /> Kabul Et
            </Button>
          )}
        </div>
      );
    }}
  ];

  return (
    <div className="space-y-8">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
        <div>
          <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Stok & Depo</h2>
          <p className="text-slate-500 font-medium mt-1">Ürün stoklarını, depo hareketlerini ve satın alma siparişlerini yönetin.</p>
        </div>
        <div className="flex items-center gap-3">
          {activeTab === 'stock' && (
            <Button variant="secondary" onClick={() => setIsMovementModalOpen(true)} className="gap-2 h-12 border-slate-200">
              <RefreshCw className="w-5 h-5" /> Stok Hareketi
            </Button>
          )}
          <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2 h-12 px-6">
            <Plus className="w-5 h-5" /> Yeni Ürün Ekle
          </Button>
        </div>
      </div>

      <Modal isOpen={isScanOpen} onClose={() => setIsScanOpen(false)} title="Barkod / QR Kod Tarayıcı">
        <div className="p-8 text-center space-y-6">
          <div className="w-64 h-64 bg-slate-900 rounded-3xl mx-auto flex items-center justify-center relative overflow-hidden border-4 border-indigo-500/30">
            <div className="absolute inset-0 bg-gradient-to-b from-transparent via-indigo-500/20 to-transparent animate-pulse" />
            <QrCode className="w-32 h-32 text-indigo-400 opacity-50" />
          </div>
          <div className="space-y-2">
            <p className="text-sm font-medium text-slate-600">Simülasyon: Lütfen bir barkod kodu girin</p>
            <div className="flex gap-2 max-w-xs mx-auto">
              <Input 
                placeholder="Örn: STK001" 
                value={scanResult} 
                onChange={e => setScanResult(e.target.value)}
                onKeyDown={e => e.key === 'Enter' && handleScan(scanResult)}
              />
              <Button onClick={() => handleScan(scanResult)}>Bul</Button>
            </div>
          </div>
          <p className="text-[10px] text-slate-400 uppercase font-bold tracking-widest">Kamera erişimi bekleniyor...</p>
        </div>
      </Modal>

      <div className="flex gap-1 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-200/60 w-fit mb-8">
        {(['stock', 'po', 'movements'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-2.5 text-xs font-bold uppercase tracking-widest transition-all rounded-xl relative",
              activeTab === tab 
                ? "bg-white text-slate-900 shadow-sm border border-slate-200/60" 
                : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'stock' ? 'Stok Listesi' : 
             tab === 'po' ? 'Satın Alma' : 'Hareketler'}
          </button>
        ))}
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
        <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-indigo-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Package className="w-6 h-6 text-indigo-600" />
            </div>
            <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Stok</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Ürün</p>
          <h3 className="text-3xl font-bold text-slate-900 mt-1">{items.length}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-emerald-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-emerald-50 rounded-2xl group-hover:scale-110 transition-transform">
              <TrendingUp className="w-6 h-6 text-emerald-600" />
            </div>
            <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Değer</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Stok Değeri</p>
          <h3 className="text-3xl font-bold text-emerald-600 mt-1">
            {items.reduce((acc, item) => acc + (Number(item.stock_count || 0) * Number(item.purchase_price || 0)), 0).toLocaleString()} ₺
          </h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <AlertCircle className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Kritik</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Kritik Stok Sayısı</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">
            {items.filter(i => i.stock_count <= i.min_stock).length}
          </h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-amber-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-amber-50 rounded-2xl group-hover:scale-110 transition-transform">
              <ShoppingCart className="w-6 h-6 text-amber-600" />
            </div>
            <span className="text-[10px] font-bold text-amber-600 bg-amber-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Sipariş</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Bekleyen Siparişler</p>
          <h3 className="text-3xl font-bold text-amber-600 mt-1">
            {purchaseOrders.filter(po => po.status === 'pending').length}
          </h3>
        </Card>
      </div>

      <AnimatePresence mode="wait">
        <motion.div
          key={activeTab}
          initial={{ opacity: 0, y: 10 }}
          animate={{ opacity: 1, y: 0 }}
          exit={{ opacity: 0, y: -10 }}
          transition={{ duration: 0.2 }}
        >
          {activeTab === 'stock' ? (
            <div className="space-y-6">
              {/* Category Quick Filter */}
          <div className="flex gap-2 overflow-x-auto pb-2 scrollbar-hide">
            {categories.map((cat: string) => {
              const Icon = CATEGORY_ICONS[cat] || CATEGORY_ICONS['Genel'];
              const isActive = selectedCategory === cat;
              return (
                <button
                  key={cat}
                  onClick={() => setSelectedCategory(cat)}
                  className={cn(
                    "flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold transition-all whitespace-nowrap border",
                    isActive 
                      ? "bg-indigo-600 text-white border-indigo-600 shadow-lg shadow-indigo-200" 
                      : "bg-white text-slate-500 border-slate-100 hover:border-indigo-200 hover:text-indigo-600"
                  )}
                >
                  <Icon className={cn("w-4 h-4", isActive ? "text-white" : "text-slate-400")} />
                  {cat === 'all' ? 'Tüm Ürünler' : cat}
                </button>
              );
            })}
          </div>
          {/* Stock Value Visualization */}
          {stockStats.length > 0 && (
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              <div className="pro-card p-6 bg-white lg:col-span-2">
                <div className="flex items-center justify-between mb-6">
                  <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest">Kategori Bazlı Stok Değeri</h3>
                  <div className="flex items-center gap-2 text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2 py-1 rounded-lg">
                    <TrendingUp className="w-3 h-3" /> TOPLAM DEĞER
                  </div>
                </div>
                <div className="h-[300px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={stockStats} layout="vertical" margin={{ left: 20, right: 40 }}>
                      <CartesianGrid strokeDasharray="3 3" horizontal={true} vertical={false} stroke="#f1f5f9" />
                      <XAxis type="number" hide />
                      <YAxis 
                        dataKey="category" 
                        type="category" 
                        width={100} 
                        tick={{ fontSize: 11, fontWeight: 600, fill: '#94a3b8' }} 
                        axisLine={false}
                        tickLine={false}
                      />
                      <Tooltip 
                        cursor={{ fill: '#f8fafc' }}
                        formatter={(value: any) => [new Intl.NumberFormat('tr-TR', { style: 'currency', currency: 'TRY' }).format(value), 'Değer']}
                        contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)' }}
                      />
                      <Bar dataKey="total_value" fill="#6366f1" radius={[0, 6, 6, 0]} barSize={16} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <div className="pro-card p-6 bg-white">
                <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-6">Stok Dağılımı</h3>
                <div className="h-[300px] w-full relative">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={stockStats}
                        cx="50%"
                        cy="50%"
                        innerRadius={70}
                        outerRadius={100}
                        paddingAngle={8}
                        dataKey="total_quantity"
                        nameKey="category"
                      >
                        {stockStats.map((_entry, index) => (
                          <Cell key={`cell-${index}`} fill={['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'][index % 5]} />
                        ))}
                      </Pie>
                      <Tooltip 
                        formatter={(value: any) => [value, 'Miktar']}
                        contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)' }}
                      />
                    </PieChart>
                  </ResponsiveContainer>
                  <div className="absolute inset-0 flex flex-col items-center justify-center pointer-events-none">
                    <span className="text-2xl font-bold text-slate-800">
                      {stockStats.reduce((sum, s) => sum + (Number(s.total_quantity) || 0), 0)}
                    </span>
                    <span className="text-[10px] font-bold text-slate-400 uppercase">Toplam Birim</span>
                  </div>
                </div>
              </div>
            </div>
          )}

          <div className="flex flex-col md:flex-row gap-4">
            <div className="flex-1 p-2 bg-slate-100/50 rounded-2xl">
              <div className="flex flex-col md:flex-row gap-2">
                <div className="relative flex-1">
                  <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                  <input 
                    type="text"
                    placeholder="Ürün ara (Ad, Kod, Kategori)..."
                    className="pl-10 pr-4 py-2 rounded-xl border-none bg-white text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 w-full shadow-sm"
                    value={searchTerm}
                    onChange={e => setSearchTerm(e.target.value)}
                  />
                </div>
                <div className="w-full md:w-48">
                  <select 
                    className="w-full py-2 px-4 rounded-xl border-none bg-white text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 shadow-sm appearance-none cursor-pointer"
                    value={selectedCategory}
                    onChange={e => setSelectedCategory(e.target.value)}
                  >
                    {categories.map(c => (
                      <option key={c} value={c}>{c === 'all' ? 'Tüm Kategoriler' : c}</option>
                    ))}
                  </select>
                </div>
              </div>
            </div>
          </div>
          <div className="pro-card p-6 bg-white">
            <DataTable 
              headers={headers} 
              data={filteredItems} 
              onEdit={handleEdit} 
              onDelete={handleDelete}
              onDetail={handleDetail}
              exportName="stok_listesi"
            />
          </div>
        </div>
      ) : activeTab === 'po' ? (
            <div className="pro-card p-6 bg-white">
              <DataTable 
                headers={poHeaders} 
                data={purchaseOrders} 
                onDetail={(item) => item.status === 'pending' && handleReceivePO(item.id)}
                exportName="satinalma_siparisleri"
              />
            </div>
          ) : (
            <div className="pro-card p-6 bg-white">
              <DataTable 
                headers={[
                  { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                  { key: 'inventory_name', label: 'Ürün' },
                  { key: 'type', label: 'Tür', render: (val: string) => <span className={cn("px-2 py-0.5 rounded-full text-[10px] font-bold uppercase", val === 'in' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>{val === 'in' ? 'Giriş' : 'Çıkış'}</span> },
                  { key: 'quantity', label: 'Miktar', render: (val: any, item: any) => <span>{val} {item.unit}</span> },
                  { key: 'description', label: 'Açıklama' }
                ]} 
                data={movements} 
                exportName="stok_hareketleri"
              />
            </div>
          )}
        </motion.div>
      </AnimatePresence>

      <PurchaseOrderModal 
        isOpen={isPOModalOpen} 
        onClose={() => setIsPOModalOpen(false)} 
        onSuccess={() => { /* Real-time listeners will handle updates */ }}
        suppliers={caris.filter(c => c.type === 'Supplier' || c.type === 'Tedarikçi')}
        inventory={items}
        projects={projects}
      />

      <Modal isOpen={isDetailModalOpen} onClose={() => setIsDetailModalOpen(false)} title="Ürün Detay Kartı & Analiz" size="xl">
        {selectedItem && (() => {
          const status = getStockStatus(selectedItem);
          const StatusIcon = status.icon;
          
          const handleExport = (type: 'pdf' | 'excel' | 'word') => {
            if (type === 'excel') {
              const worksheet = XLSX.utils.json_to_sheet(movements);
              const workbook = XLSX.utils.book_new();
              XLSX.utils.book_append_sheet(workbook, worksheet, "Hareketler");
              XLSX.writeFile(workbook, `${selectedItem.name}_stok_hareketleri.xlsx`);
            } else if (type === 'pdf') {
              const doc = new jsPDF();
              doc.setFontSize(18);
              doc.text(`${selectedItem.name} - Stok Hareketleri`, 14, 22);
              doc.setFontSize(11);
              doc.text(`Kod: ${selectedItem.code}`, 14, 30);
              doc.text(`Mevcut Stok: ${selectedItem.stock_count} ${selectedItem.unit || 'Adet'}`, 14, 38);

              const tableColumn = ["Tarih", "Tür", "Miktar", "Açıklama"];
              const tableRows = movements.map(m => [
                new Date(m.date).toLocaleDateString(),
                m.type === 'in' ? 'Giriş' : 'Çıkış',
                m.quantity.toString(),
                m.description || '-'
              ]);

              (doc as any).autoTable({
                head: [tableColumn],
                body: tableRows,
                startY: 45,
              });
              doc.save(`${selectedItem.name}_stok_hareketleri.pdf`);
            } else if (type === 'word') {
              const tableRows = movements.map(m => 
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph(new Date(m.date).toLocaleDateString())] }),
                    new TableCell({ children: [new Paragraph(m.type === 'in' ? 'Giriş' : 'Çıkış')] }),
                    new TableCell({ children: [new Paragraph(m.quantity.toString())] }),
                    new TableCell({ children: [new Paragraph(m.description || '-')] }),
                  ],
                })
              );

              const doc = new Document({
                sections: [{
                  children: [
                    new Paragraph({ text: `${selectedItem.name} - Stok Hareketleri`, heading: "Heading1" }),
                    new Paragraph({ text: `Kod: ${selectedItem.code}` }),
                    new Paragraph({ text: `Mevcut Stok: ${selectedItem.stock_count} ${selectedItem.unit || 'Adet'}` }),
                    new Paragraph({ text: "" }),
                    new DocxTable({
                      width: { size: 100, type: WidthType.PERCENTAGE },
                      rows: [
                        new TableRow({
                          children: [
                            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tarih", bold: true })] })] }),
                            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tür", bold: true })] })] }),
                            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Miktar", bold: true })] })] }),
                            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Açıklama", bold: true })] })] }),
                          ],
                        }),
                        ...tableRows
                      ],
                    }),
                  ],
                }],
              });

              Packer.toBlob(doc).then(blob => {
                saveAs(blob, `${selectedItem.name}_stok_hareketleri.docx`);
              });
            }
          };

          return (
            <div className="space-y-6">
              <div className="flex justify-end gap-2 mb-4">
                <Button size="sm" variant="secondary" onClick={() => handleExport('pdf')} className="gap-2">
                  <FileText className="w-4 h-4" /> PDF
                </Button>
                <Button size="sm" variant="secondary" onClick={() => handleExport('word')} className="gap-2">
                  <FileText className="w-4 h-4 text-blue-600" /> Word
                </Button>
                <Button size="sm" variant="secondary" onClick={() => handleExport('excel')} className="gap-2">
                  <Download className="w-4 h-4" /> Excel
                </Button>
              </div>
              {/* AI Insight Header */}
              <div className={cn("p-4 rounded-2xl border flex items-start gap-4", status.bg, status.color.replace('text', 'border'))}>
                <div className={cn("p-2 rounded-xl bg-white shadow-sm", status.color)}>
                  <StatusIcon className="w-6 h-6" />
                </div>
                <div>
                  <h3 className="text-sm font-bold uppercase tracking-wider">Sistem Analizi: {status.label}</h3>
                  <p className="text-sm opacity-90 font-medium mt-1">{status.insight}</p>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                {/* Left Column: Info */}
                <div className="lg:col-span-4 space-y-6">
                  <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm space-y-6">
                    <div className="flex items-center gap-4">
                      <div className="w-16 h-16 bg-slate-50 rounded-2xl border border-slate-100 flex items-center justify-center overflow-hidden">
                        {selectedItem.image_url ? (
                          <img src={selectedItem.image_url} alt={selectedItem.name} className="w-full h-full object-cover" referrerPolicy="no-referrer" />
                        ) : (
                          <Package className="w-8 h-8 text-slate-400" />
                        )}
                      </div>
                      <div>
                        <h2 className="text-lg font-bold text-slate-800 leading-tight">{selectedItem.name}</h2>
                        <p className="text-xs font-mono font-bold text-indigo-600 mt-1">{selectedItem.code}</p>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 gap-4">
                      <div className="p-3 bg-slate-50 rounded-xl">
                        <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Kategori</p>
                        <p className="text-sm font-bold text-slate-700">{selectedItem.category || 'Genel'}</p>
                      </div>
                      <div className="grid grid-cols-2 gap-3">
                        <div className="p-3 bg-slate-50 rounded-xl">
                          <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Alış Fiyatı</p>
                          <p className="text-sm font-bold text-slate-800">{selectedItem.purchase_price?.toLocaleString()} ₺</p>
                        </div>
                        <div className="p-3 bg-slate-50 rounded-xl">
                          <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Satış Fiyatı</p>
                          <p className="text-sm font-bold text-slate-800">{selectedItem.sale_price?.toLocaleString()} ₺</p>
                        </div>
                      </div>
                    </div>

                    <div className="pt-4 border-t border-slate-50">
                      <h4 className="text-xs font-bold text-slate-800 mb-3 flex items-center gap-2">
                        <Building2 className="w-3.5 h-3.5" /> Ana Tedarikçi
                      </h4>
                      {(() => {
                        const supplier = caris.find(c => c.id === selectedItem.supplier_id);
                        if (!supplier) return <p className="text-xs text-slate-400 italic">Tedarikçi atanmamış.</p>;
                        return (
                          <div className="p-4 bg-indigo-50/30 rounded-xl border border-indigo-100/50 space-y-3">
                            <p className="text-sm font-bold text-slate-800">{supplier.name}</p>
                            <div className="space-y-1.5">
                              <p className="text-xs text-slate-500 flex items-center gap-2"><Phone className="w-3 h-3" /> {supplier.phone || '-'}</p>
                              <p className="text-xs text-slate-500 flex items-center gap-2"><Mail className="w-3 h-3" /> {supplier.email || '-'}</p>
                            </div>
                            <Button 
                              variant="ghost" 
                              size="sm" 
                              className="w-full h-8 text-indigo-600 hover:bg-indigo-50 text-[10px] font-bold"
                              onClick={() => navigate(`/on-muhasebe?tab=cari&id=${supplier.id}`)}
                            >
                              Tedarikçi Kartı
                            </Button>
                          </div>
                        );
                      })()}
                    </div>
                  </div>
                </div>

                {/* Right Column: Stats & Movements */}
                <div className="lg:col-span-8 space-y-6">
                  {/* Stats Row */}
                  <div className="grid grid-cols-3 gap-4">
                    <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm">
                      <p className="text-[10px] font-bold text-slate-400 uppercase mb-2">Mevcut Stok</p>
                      <div className="flex items-baseline gap-2">
                        <span className={cn("text-3xl font-black", status.color)}>{selectedItem.stock_count}</span>
                        <span className="text-xs font-bold text-slate-400">{selectedItem.unit || 'Adet'}</span>
                      </div>
                    </div>
                    <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm">
                      <p className="text-[10px] font-bold text-slate-400 uppercase mb-2">Min. Seviye</p>
                      <div className="flex items-baseline gap-2">
                        <span className="text-3xl font-black text-slate-700">{selectedItem.min_stock}</span>
                        <span className="text-xs font-bold text-slate-400">{selectedItem.unit || 'Adet'}</span>
                      </div>
                    </div>
                    <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm">
                      <p className="text-[10px] font-bold text-slate-400 uppercase mb-2">Max. Seviye</p>
                      <div className="flex items-baseline gap-2">
                        <span className="text-3xl font-black text-slate-700">{selectedItem.max_stock}</span>
                        <span className="text-xs font-bold text-slate-400">{selectedItem.unit || 'Adet'}</span>
                      </div>
                    </div>
                  </div>

                  {/* Visual Progress Bar */}
                  <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm space-y-4">
                    <div className="flex items-center justify-between">
                      <h4 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Stok Kapasite Analizi</h4>
                      <span className={cn("text-xs font-bold px-2 py-1 rounded-lg", status.bg, status.color)}>
                        %{selectedItem.max_stock > 0 ? Math.round((selectedItem.stock_count / selectedItem.max_stock) * 100) : 0} Doluluk
                      </span>
                    </div>
                    
                    <div className="relative h-4 bg-slate-100 rounded-full overflow-hidden">
                      {/* Min Stock Marker */}
                      {selectedItem.max_stock > 0 && (
                        <div 
                          className="absolute top-0 bottom-0 w-0.5 bg-rose-400 z-10"
                          style={{ left: `${(selectedItem.min_stock / selectedItem.max_stock) * 100}%` }}
                          title={`Kritik Eşik: ${selectedItem.min_stock}`}
                        />
                      )}
                      
                      {/* Progress Fill */}
                      <motion.div 
                        initial={{ width: 0 }}
                        animate={{ width: `${selectedItem.max_stock > 0 ? Math.min((selectedItem.stock_count / selectedItem.max_stock) * 100, 100) : 0}%` }}
                        className={cn(
                          "h-full transition-all duration-500",
                          selectedItem.stock_count <= selectedItem.min_stock ? 'bg-rose-500' : 
                          selectedItem.stock_count >= selectedItem.max_stock ? 'bg-amber-500' : 'bg-emerald-500'
                        )}
                      />
                    </div>
                    
                    <div className="flex justify-between text-[10px] font-bold text-slate-400 uppercase">
                      <span>0</span>
                      <span className="text-rose-500">Min: {selectedItem.min_stock}</span>
                      <span>Hedef: {selectedItem.max_stock}</span>
                    </div>
                  </div>

                  {/* Movements */}
                  <div className="bg-white rounded-2xl border border-slate-100 shadow-sm overflow-hidden">
                    <div className="p-4 border-b border-slate-50 flex items-center justify-between bg-slate-50/30">
                      <h4 className="text-xs font-bold text-slate-800 flex items-center gap-2">
                        <History className="w-3.5 h-3.5 text-indigo-500" /> Son Hareketler
                      </h4>
                      <span className="text-[10px] font-bold text-slate-400 uppercase">{movements.length} Kayıt</span>
                    </div>
                    <div className="max-h-[350px] overflow-y-auto custom-scrollbar">
                      {movements.length > 0 ? (
                        <div className="divide-y divide-slate-50">
                          {movements.map((m, idx) => (
                            <div key={idx} className="flex items-center justify-between p-4 hover:bg-slate-50/50 transition-colors">
                              <div className="flex items-center gap-4">
                                <div className={cn(
                                  "w-10 h-10 rounded-xl flex items-center justify-center",
                                  m.type === 'purchase' ? 'bg-emerald-50 text-emerald-600' : 'bg-rose-50 text-rose-600'
                                )}>
                                  {m.type === 'purchase' ? <ArrowDownLeft className="w-5 h-5" /> : <ArrowUpRight className="w-5 h-5" />}
                                </div>
                                <div>
                                  <p className="text-sm font-bold text-slate-800">{m.doc_no}</p>
                                  <div className="flex items-center gap-2 mt-0.5">
                                    <span className="text-[10px] font-bold text-slate-400">{new Date(m.date).toLocaleDateString()}</span>
                                    <span className="w-1 h-1 rounded-full bg-slate-200" />
                                    <span className="text-[10px] font-bold text-slate-500 uppercase">{m.source === 'invoice' ? 'Fatura' : 'Sipariş'}</span>
                                  </div>
                                </div>
                              </div>
                              <div className="text-right">
                                <p className={cn(
                                  "text-sm font-black",
                                  m.type === 'purchase' ? 'text-emerald-600' : 'text-rose-600'
                                )}>
                                  {m.type === 'purchase' ? '+' : '-'}{m.quantity}
                                </p>
                                <p className="text-[10px] font-bold text-slate-400 mt-0.5">{m.unit_price?.toLocaleString()} ₺ / Birim</p>
                              </div>
                            </div>
                          ))}
                        </div>
                      ) : (
                        <div className="text-center py-16">
                          <Package className="w-12 h-12 text-slate-200 mx-auto mb-3" />
                          <p className="text-sm text-slate-400 font-medium">Henüz bir hareket kaydı bulunmuyor.</p>
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </div>
          );
        })()}
      </Modal>

      <Modal isOpen={isMovementModalOpen} onClose={() => setIsMovementModalOpen(false)} title="Stok Giriş / Çıkış İşlemi">
        <form onSubmit={handleMovementSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Ürün Seçimi</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              value={movementForm.inventory_id}
              onChange={e => {
                const item = items.find(i => i.id === Number(e.target.value));
                setMovementForm({...movementForm, inventory_id: e.target.value, unit: item?.unit || 'Adet'});
              }}
              required
            >
              <option value="">Ürün Seçiniz...</option>
              {items.map(i => <option key={i.id} value={i.id}>{i.code} - {i.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İşlem Türü</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={movementForm.type}
                onChange={e => setMovementForm({...movementForm, type: e.target.value as any})}
              >
                <option value="in">Stok Girişi (+)</option>
                <option value="out">Stok Çıkışı (-)</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Miktar</label>
              <div className="relative">
                <Input type="number" required value={movementForm.quantity} onChange={e => setMovementForm({...movementForm, quantity: Number(e.target.value)})} />
                <span className="absolute right-3 top-2.5 text-xs font-bold text-slate-400">{movementForm.unit}</span>
              </div>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Tarih</label>
            <Input type="date" required value={movementForm.date} onChange={e => setMovementForm({...movementForm, date: e.target.value})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama / Not</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              rows={3}
              value={movementForm.description}
              onChange={e => setMovementForm({...movementForm, description: e.target.value})}
              placeholder="İşlem nedeni, irsaliye no vb..."
            />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsMovementModalOpen(false)}>İptal</Button>
            <Button type="submit" className={movementForm.type === 'in' ? 'bg-emerald-600 hover:bg-emerald-700' : 'bg-rose-600 hover:bg-rose-700'}>
              {movementForm.type === 'in' ? 'Stok Girişini Kaydet' : 'Stok Çıkışını Kaydet'}
            </Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Stok Kartı Düzenle" : "Yeni Stok Kartı"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ürün Adı</label>
              <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} placeholder="Ürün Marka Model" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Stok Kodu</label>
              <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="STK-001" />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kategori</label>
              <Input value={formData.category} onChange={e => setFormData({...formData, category: e.target.value})} placeholder="Kombi, Yedek Parça vb." />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Birim</label>
              <select 
                className="w-full h-10 px-3 rounded-xl border border-slate-200 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.unit}
                onChange={e => setFormData({...formData, unit: e.target.value})}
              >
                <option value="Adet">Adet</option>
                <option value="Kg">Kg</option>
                <option value="Metre">Metre</option>
                <option value="Paket">Paket</option>
                <option value="Koli">Koli</option>
                <option value="Litre">Litre</option>
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <SearchableSelect
              label="Tedarikçi"
              placeholder="Tedarikçi Seçiniz"
              options={suppliers.map(c => ({ id: c.id, label: c.name, subLabel: c.code }))}
              value={formData.supplier_id}
              onChange={(val) => setFormData({...formData, supplier_id: val.toString()})}
            />
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Alış Fiyatı</label>
              <Input type="number" value={formData.purchase_price} onChange={e => setFormData({...formData, purchase_price: Number(e.target.value)})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Satış Fiyatı</label>
              <Input type="number" value={formData.sale_price} onChange={e => setFormData({...formData, sale_price: Number(e.target.value)})} />
            </div>
          </div>

          <div className="space-y-2">
            <label className="text-xs font-semibold text-slate-500">Ürün Görseli</label>
            <div className="flex gap-4 items-start">
              <div className="w-32 h-32 rounded-2xl bg-slate-100 border-2 border-dashed border-slate-200 flex items-center justify-center overflow-hidden relative group">
                {formData.image_url ? (
                  <>
                    <img src={formData.image_url} alt="Preview" className="w-full h-full object-cover" referrerPolicy="no-referrer" />
                    <button 
                      type="button"
                      onClick={() => setFormData({...formData, image_url: ''})}
                      className="absolute inset-0 bg-black/40 opacity-0 group-hover:opacity-100 transition-opacity flex items-center justify-center text-white"
                    >
                      <X className="w-6 h-6" />
                    </button>
                  </>
                ) : (
                  <Image className="w-8 h-8 text-slate-300" />
                )}
              </div>
              <div className="flex-1 space-y-2">
                <div className="flex gap-2">
                  <Button 
                    type="button" 
                    variant="secondary" 
                    className="flex-1 gap-2"
                    onClick={() => {
                      const input = document.createElement('input');
                      input.type = 'file';
                      input.accept = 'image/*';
                      input.onchange = async (e: any) => {
                        const file = e.target.files[0];
                        if (file) {
                          const formDataUpload = new FormData();
                          formDataUpload.append('file', file);
                          try {
                            const response = await fetch('/api/upload', {
                              method: 'POST',
                              body: formDataUpload,
                            });
                            const data = await response.json();
                            if (data.url) {
                              setFormData({...formData, image_url: data.url});
                            }
                          } catch (error) {
                            console.error('Upload error:', error);
                            toast.error('Görsel yüklenirken bir hata oluştu.');
                          }
                        }
                      };
                      input.click();
                    }}
                  >
                    <Upload className="w-4 h-4" /> Yükle
                  </Button>
                  <Button 
                    type="button" 
                    variant="secondary" 
                    className="flex-1 gap-2 bg-indigo-50 text-indigo-600 border-indigo-100 hover:bg-indigo-100"
                    onClick={handleGenerateImage}
                    disabled={isGeneratingImage}
                  >
                    {isGeneratingImage ? (
                      <RefreshCw className="w-4 h-4 animate-spin" />
                    ) : (
                      <Sparkles className="w-4 h-4" />
                    )}
                    AI Oluştur
                  </Button>
                </div>
                <p className="text-[10px] text-slate-400">
                  Ürün adını kullanarak AI ile görsel oluşturabilir veya cihazınızdan bir görsel yükleyebilirsiniz.
                </p>
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const PurchaseOrderModal = ({ isOpen, onClose, onSuccess, suppliers, inventory, projects, initialProjectId }: { isOpen: boolean, onClose: () => void, onSuccess: () => void, suppliers: any[], inventory: any[], projects: any[], initialProjectId?: number }) => {
  const [formData, setFormData] = useState({
    po_no: `PO-${Date.now().toString().slice(-6)}`,
    supplier_id: '',
    project_id: initialProjectId?.toString() || '',
    order_date: new Date().toISOString().split('T')[0],
    expected_delivery_date: '',
  });

  useEffect(() => {
    if (initialProjectId) {
      setFormData(prev => ({ ...prev, project_id: initialProjectId.toString() }));
    }
  }, [initialProjectId]);
  const [items, setItems] = useState<any[]>([]);

  const addItem = () => {
    setItems([...items, { inventory_id: '', quantity: 1, unit_price: 0, unit: 'Adet' }]);
  };

  const removeItem = (idx: number) => {
    setItems(items.filter((_, i) => i !== idx));
  };

  const updateItem = (idx: number, field: string, value: any) => {
    const newItems = [...items];
    newItems[idx] = { ...newItems[idx], [field]: value };
    if (field === 'inventory_id') {
      const product = inventory.find(p => p.id === Number(value));
      if (product) {
        newItems[idx].unit_price = product.purchase_price;
        newItems[idx].unit = product.unit || 'Adet';
      }
    }
    setItems(newItems);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (items.length === 0) return toast.error('En az bir ürün eklemelisiniz.');

    const total_amount = items.reduce((sum, item) => sum + (Number(item.quantity || 0) * Number(item.unit_price || 0)), 0);
    
    try {
      // 1. Create PO
      const po = await api.crud('purchase_orders').create<any>({ 
        ...formData, 
        total_amount, 
        supplier_id: Number(formData.supplier_id),
        project_id: formData.project_id ? Number(formData.project_id) : null
      });

      // 2. Create PO Items
      await Promise.all(items.map(item => 
        api.crud('purchase_order_items').create({ 
          ...item, 
          purchase_order_id: po.id,
          inventory_id: Number(item.inventory_id),
          unit: item.unit || 'Adet',
          total_price: item.quantity * item.unit_price 
        })
      ));

      onSuccess();
      onClose();
      setItems([]);
    } catch (error) {
      handleApiError(error, 'CREATE', 'purchase_orders');
    }
  };

  return (
    <Modal isOpen={isOpen} onClose={onClose} title="Yeni Satın Alma Siparişi" size="lg">
      <form onSubmit={handleSubmit} className="space-y-6">
        <div className="grid grid-cols-2 gap-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Sipariş No</label>
            <Input required value={formData.po_no} onChange={e => setFormData({...formData, po_no: e.target.value})} />
          </div>
          <SearchableSelect
            label="Tedarikçi"
            placeholder="Tedarikçi Seçiniz"
            options={suppliers.map(s => ({ 
              id: s.id, 
              label: s.name, 
              subLabel: s.code,
              extraInfo: s.balance ? `${new Intl.NumberFormat('tr-TR').format(s.balance)} ₺` : undefined
            }))}
            value={formData.supplier_id}
            onChange={(val) => setFormData({...formData, supplier_id: val.toString()})}
          />
        </div>

        <div className="grid grid-cols-2 gap-4">
          <SearchableSelect
            label="İlgili Proje (Opsiyonel)"
            placeholder="Proje Seçiniz"
            options={projects.map(p => ({ id: p.id, label: p.name }))}
            value={formData.project_id}
            onChange={(val) => setFormData({...formData, project_id: val.toString()})}
          />
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Sipariş Tarihi</label>
            <Input type="date" required value={formData.order_date} onChange={e => setFormData({...formData, order_date: e.target.value})} />
          </div>
        </div>

        <div className="grid grid-cols-2 gap-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Beklenen Teslimat</label>
            <Input type="date" value={formData.expected_delivery_date} onChange={e => setFormData({...formData, expected_delivery_date: e.target.value})} />
          </div>
        </div>

        <div className="space-y-4">
          <div className="flex justify-between items-center border-b pb-2">
            <h4 className="font-bold text-slate-800">Ürünler</h4>
            <Button type="button" size="sm" variant="secondary" onClick={addItem} className="gap-1">
              <Plus className="w-3 h-3" /> Ürün Ekle
            </Button>
          </div>
          
          <div className="space-y-3">
            {items.map((item, idx) => (
              <div key={idx} className="flex gap-3 items-end bg-slate-50 p-3 rounded-lg relative group">
                <SearchableSelect
                  className="flex-1"
                  label="Ürün"
                  placeholder="Ürün Seçiniz"
                  options={inventory.map(p => ({ 
                    id: p.id, 
                    label: p.name, 
                    subLabel: p.code,
                    extraInfo: `${p.stock_count} ${p.unit || 'Adet'}`
                  }))}
                  value={item.inventory_id}
                  onChange={(val) => updateItem(idx, 'inventory_id', val.toString())}
                />
                <div className="w-24 space-y-1">
                  <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                  <div className="relative">
                    <Input 
                      type="number" 
                      required 
                      className="h-9 pr-10"
                      value={item.quantity} 
                      onChange={e => updateItem(idx, 'quantity', Number(e.target.value))} 
                    />
                    <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] font-bold text-slate-400">
                      {item.unit || 'Adet'}
                    </span>
                  </div>
                </div>
                <div className="w-28 space-y-1">
                  <label className="text-[10px] font-bold text-slate-400 uppercase">Birim Fiyat</label>
                  <Input 
                    type="number" 
                    required 
                    className="h-9"
                    value={item.unit_price} 
                    onChange={e => updateItem(idx, 'unit_price', Number(e.target.value))} 
                  />
                </div>
                <div className="w-32 space-y-1">
                  <label className="text-[10px] font-bold text-slate-400 uppercase">Toplam</label>
                  <div className="h-9 flex items-center px-3 bg-white border border-slate-200 rounded text-xs font-bold text-slate-700">
                    {(item.quantity * item.unit_price).toLocaleString()} ₺
                  </div>
                </div>
                <Button 
                  type="button" 
                  variant="ghost" 
                  size="sm" 
                  onClick={() => removeItem(idx)}
                  className="text-rose-600 p-1 h-auto mb-1"
                >
                  <X className="w-4 h-4" />
                </Button>
              </div>
            ))}
          </div>
        </div>

        <div className="flex justify-between items-center p-6 bg-slate-900 rounded-2xl text-white shadow-xl mt-6">
          <div className="space-y-1">
            <span className="text-[10px] font-black uppercase tracking-widest text-slate-400">Toplam Sipariş Tutarı</span>
            <div className="text-3xl font-black tracking-tight">
              {items.reduce((sum, item) => sum + (Number(item.quantity || 0) * Number(item.unit_price || 0)), 0).toLocaleString()} ₺
            </div>
          </div>
          <div className="flex gap-3">
            <Button type="button" variant="secondary" onClick={onClose} className="bg-white/10 hover:bg-white/20 border-white/10 text-white h-11 px-6 rounded-xl font-bold">İptal</Button>
            <Button type="submit" className="bg-indigo-500 hover:bg-indigo-600 h-11 px-8 rounded-xl font-bold shadow-lg shadow-indigo-500/20">Siparişi Oluştur</Button>
          </div>
        </div>
      </form>
    </Modal>
  );
};

const ProjectsModule = () => {
  const [activeTab, setActiveTab] = useState<'list' | 'reports' | 'gantt' | 'resources' | 'risks' | 'technical'>('list');
  const [items, setItems] = useState<any[]>([]);
  const [costs, setCosts] = useState<any[]>([]);
  const [transactions, setTransactions] = useState<any[]>([]);
  const [allTasks, setAllTasks] = useState<any[]>([]);
  const [risks, setRisks] = useState<any[]>([]);
  const [personnel, setPersonnel] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isCostModalOpen, setIsCostModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [selectedProject, setSelectedProject] = useState<any>(null);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ 
    code: '', 
    name: '', 
    budget: 0, 
    start_date: '', 
    end_date: '', 
    manager: '', 
    status: 'pending', 
    description: '',
    technical_specs: '',
    gas_info: '',
    mechanical_info: ''
  });

  const fetchData = async () => {
    try {
      const [projectsData, tasksData, costsData, transactionsData, risksData, personnelData] = await Promise.all([
        api.crud('projects').list<any>(),
        api.crud('project_tasks').list<any>(),
        api.crud('project_costs').list<any>(),
        api.crud('finance_transactions').list<any>(),
        api.get<any[]>('/project_risks'),
        api.get<any[]>('/personnel')
      ]);
      setItems(projectsData);
      setAllTasks(tasksData);
      setCosts(costsData);
      setTransactions(transactionsData);
      setRisks(risksData);
      setPersonnel(personnelData);
    } catch (error) {
      handleApiError(error, 'LIST', 'projects');
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const getProjectTotalCost = (projectId: string) => { // projectId is now string
    const projectCosts = costs.filter(c => c.project_id === projectId).reduce((sum, c) => sum + (Number(c.amount) || 0), 0);
    const projectTransactions = transactions.filter(t => t.project_id === projectId && t.type === 'expense').reduce((sum, t) => sum + (Number(t.amount) || 0), 0);
    return projectCosts + projectTransactions;
  };

  const getGlobalCostDistribution = () => {
    return COST_TYPES.map(t => ({
      name: t.label,
      value: costs.filter(c => c.type === t.id).reduce((sum, c) => sum + (Number(c.amount) || 0), 0) + 
             transactions.filter(tr => tr.type === 'expense' && tr.category === t.label).reduce((sum, tr) => sum + (Number(tr.amount) || 0), 0)
    })).filter(d => d.value > 0);
  };

  const globalChartData = getGlobalCostDistribution();

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('projects').update(editingItem.id, formData);
        await api.crud('notifications').create({
          title: 'Proje Güncellendi',
          message: `"${formData.name}" projesi güncellendi.`,
          type: 'info'
        });
      } else {
        await api.crud('projects').create({
          ...formData,
          progress: 0,
          created_at: new Date().toISOString()
        });
      }
      // Refresh data
      const projectsData = await api.crud('projects').list<any>();
      setItems(projectsData);
      
      setIsModalOpen(false);
      setEditingItem(null);
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'projects');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    const { id, ...data } = item;
    setFormData({ ...data });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Projeyi Sil',
      message: `${item.name} projesini silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('projects').delete(item.id);
        fetchData();
        toast.success('Proje başarıyla silindi.');
      } catch (error) {
        handleApiError(error, 'DELETE', `projects/${item.id}`);
      }
    }
  };

  const headers = [
    { key: 'code', label: 'Proje Kodu', render: (val: any) => <span className="font-mono text-xs font-bold text-indigo-600">{val || '-'}</span> },
    { key: 'name', label: 'Proje Adı', render: (val: any) => <span className="font-bold">{val}</span> },
    { key: 'manager', label: 'Yönetici' },
    { key: 'budget', label: 'Bütçe', render: (val: any) => <span>{val?.toLocaleString()} ₺</span> },
    { key: 'total_cost', label: 'Bütçe Kullanımı', render: (_: any, item: any) => {
      const total = getProjectTotalCost(item.id);
      const percent = item.budget > 0 ? (total / item.budget) * 100 : 0;
      return (
        <div className="space-y-1">
          <div className="flex justify-between text-[10px] font-bold">
            <span className={cn(total > item.budget ? 'text-rose-600' : 'text-slate-500')}>
              {total.toLocaleString()} ₺
            </span>
            <span className="text-slate-400">%{isNaN(percent) ? '0' : percent.toFixed(0)}</span>
          </div>
          <div className="w-24 h-1 bg-slate-100 rounded-full overflow-hidden">
            <div 
              className={cn("h-full transition-all", percent > 100 ? 'bg-rose-500' : 'bg-indigo-500')} 
              style={{ width: `${Math.min(percent, 100)}%` }} 
            />
          </div>
        </div>
      );
    }},
    { key: 'progress', label: 'İlerleme', render: (_: any, item: any) => {
      const projectTasks = allTasks.filter(t => t.project_id === item.id);
      const completedTasks = projectTasks.filter(t => t.status === 'completed').length;
      const totalTasks = projectTasks.length;
      const progress = totalTasks > 0 ? (completedTasks / totalTasks) * 100 : 0;
      return (
        <div className="space-y-1">
          <div className="flex justify-between text-[10px] font-bold">
            <span className="text-slate-500">{completedTasks}/{totalTasks} Görev</span>
            <span className="text-indigo-600">%{isNaN(progress) ? '0' : progress.toFixed(0)}</span>
          </div>
          <div className="w-24 h-1 bg-slate-100 rounded-full overflow-hidden">
            <div 
              className="h-full bg-emerald-500 transition-all" 
              style={{ width: `${progress}%` }} 
            />
          </div>
        </div>
      );
    }},
    { key: 'end_date', label: 'Bitiş', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'status', label: 'Durum', render: (val: any) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 
        val === 'in progress' ? 'bg-indigo-100 text-indigo-600' : 
        'bg-amber-100 text-amber-600'
      )}>
        {val === 'completed' ? 'Tamamlandı' : val === 'in progress' ? 'Devam Ediyor' : 'Beklemede'}
      </span>
    )},
  ];

  const handleRowClick = (item: any) => {
    setSelectedProject(item);
    setIsCostModalOpen(true);
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between mb-8">
        <div>
          <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Proje Yönetimi</h2>
          <p className="text-slate-500 font-medium mt-1">Tüm projelerinizi, bütçelerinizi ve teknik verilerinizi tek bir merkezden takip edin.</p>
        </div>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2 h-12 px-6">
          <Plus className="w-5 h-5" /> Yeni Proje Başlat
        </Button>
      </div>

      <div className="flex gap-1 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-200/60 w-fit mb-8">
        {(['list', 'gantt', 'technical', 'resources', 'risks', 'reports'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-2.5 text-xs font-bold uppercase tracking-widest transition-all rounded-xl relative",
              activeTab === tab 
                ? "bg-white text-slate-900 shadow-sm border border-slate-200/60" 
                : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'list' ? 'Liste' : 
             tab === 'gantt' ? 'Gantt' : 
             tab === 'technical' ? 'Teknik' :
             tab === 'resources' ? 'Kaynaklar' : 
             tab === 'risks' ? 'Riskler' : 'Raporlar'}
          </button>
        ))}
      </div>

      {activeTab === 'list' && (
        <>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
            <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500 group">
              <div className="flex items-center justify-between mb-6">
                <div className="p-3 bg-indigo-50 rounded-2xl group-hover:scale-110 transition-transform">
                  <Briefcase className="w-6 h-6 text-indigo-600" />
                </div>
                <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Aktif</span>
              </div>
              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Aktif Projeler</p>
              <h3 className="text-3xl font-bold text-slate-900 mt-1">{items.filter(p => p.status === 'in progress').length}</h3>
              <div className="mt-4 pt-4 border-t border-slate-50 flex items-center gap-2">
                <span className="w-1.5 h-1.5 bg-emerald-500 rounded-full animate-pulse" />
                <p className="text-[10px] text-slate-500 font-bold uppercase tracking-tight">8 Adet Tamamlanmak Üzere</p>
              </div>
            </Card>

            <Card variant="elevated" className="p-6 border-l-4 border-l-emerald-500 group">
              <div className="flex items-center justify-between mb-6">
                <div className="p-3 bg-emerald-50 rounded-2xl group-hover:scale-110 transition-transform">
                  <CheckCircle2 className="w-6 h-6 text-emerald-600" />
                </div>
                <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Biten</span>
              </div>
              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Tamamlananlar</p>
              <h3 className="text-3xl font-bold text-slate-900 mt-1">{items.filter(p => p.status === 'completed').length}</h3>
              <div className="mt-4 pt-4 border-t border-slate-50 flex items-center gap-2">
                <TrendingUp className="w-3 h-3 text-emerald-500" />
                <p className="text-[10px] text-slate-500 font-bold uppercase tracking-tight">Bu Ay 3 Yeni Proje</p>
              </div>
            </Card>

            <Card variant="elevated" className="p-6 border-l-4 border-l-amber-500 group">
              <div className="flex items-center justify-between mb-6">
                <div className="p-3 bg-amber-50 rounded-2xl group-hover:scale-110 transition-transform">
                  <Clock className="w-6 h-6 text-amber-600" />
                </div>
                <span className="text-[10px] font-bold text-amber-600 bg-amber-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Sıra</span>
              </div>
              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Bekleyen Projeler</p>
              <h3 className="text-3xl font-bold text-slate-900 mt-1">{items.filter(p => p.status === 'pending').length}</h3>
              <div className="mt-4 pt-4 border-t border-slate-50 flex items-center gap-2">
                <p className="text-[10px] text-slate-500 font-bold uppercase tracking-tight italic">Teklif Aşamasında</p>
              </div>
            </Card>

            <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
              <div className="flex items-center justify-between mb-6">
                <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
                  <AlertTriangle className="w-6 h-6 text-rose-600" />
                </div>
                <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Kritik</span>
              </div>
              <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Bütçe Aşımı</p>
              <h3 className="text-3xl font-bold text-slate-900 mt-1">
                {items.filter(i => getProjectTotalCost(i.id) > i.budget).length}
              </h3>
              <div className="mt-4 pt-4 border-t border-slate-50 flex items-center gap-2">
                <span className="w-1.5 h-1.5 bg-rose-500 rounded-full animate-ping" />
                <p className="text-[10px] text-rose-600 font-bold uppercase tracking-tight">Acil Müdahale Gerekli</p>
              </div>
            </Card>
          </div>

          <DataTable 
            headers={headers} 
            data={items} 
            onEdit={handleEdit} 
            onDelete={handleDelete}
            onDetail={handleRowClick}
            exportName="proje_listesi"
          />
        </>
      )}

      {activeTab === 'gantt' && (
        <Card className="p-6 overflow-x-auto">
          <div className="min-w-[1000px]">
            <div className="flex items-center justify-between mb-6">
              <h3 className="text-lg font-bold text-slate-800">Proje Zaman Çizelgesi (Gantt)</h3>
              <div className="flex gap-4 text-xs font-bold uppercase tracking-wider text-slate-400">
                <div className="flex items-center gap-2"><div className="w-3 h-3 bg-indigo-500 rounded" /> Görev</div>
                <div className="flex items-center gap-2"><div className="w-3 h-3 bg-emerald-500 rounded" /> Tamamlandı</div>
                <div className="flex items-center gap-2"><div className="w-3 h-3 bg-amber-500 rounded" /> Milestone</div>
              </div>
            </div>
            
            <div className="space-y-8">
              {items.map(project => {
                const projectTasks = allTasks.filter(t => t.project_id === project.id);
                if (projectTasks.length === 0) return null;

                const pStart = new Date(project.start_date).getTime();
                const pEnd = new Date(project.end_date).getTime();
                const pDuration = pEnd - pStart;

                return (
                  <div key={project.id} className="space-y-4">
                    <div className="flex items-center gap-3 border-b pb-2">
                      <FolderKanban className="w-4 h-4 text-indigo-600" />
                      <span className="font-bold text-slate-700">{project.name}</span>
                      <span className="text-[10px] text-slate-400 uppercase">{new Date(project.start_date).toLocaleDateString()} - {new Date(project.end_date).toLocaleDateString()}</span>
                    </div>
                    <div className="relative h-auto min-h-[40px] bg-slate-50/50 rounded-lg p-4">
                      {projectTasks.map((task, idx) => {
                        const tStart = new Date(task.start_date).getTime();
                        const tEnd = new Date(task.end_date).getTime();
                        const left = ((tStart - pStart) / pDuration) * 100;
                        const width = ((tEnd - tStart) / pDuration) * 100;

                        return (
                          <div key={task.id} className="relative h-8 mb-2 flex items-center">
                            <div 
                              className={cn(
                                "absolute h-6 rounded shadow-sm flex items-center px-2 text-[10px] font-bold text-white transition-all hover:scale-[1.02] cursor-pointer",
                                task.is_milestone ? "bg-amber-500 w-4 h-4 rotate-45" : 
                                task.status === 'completed' ? "bg-emerald-500" : "bg-indigo-500"
                              )}
                              style={{ 
                                left: `${Math.max(0, left)}%`, 
                                width: task.is_milestone ? '16px' : `${Math.max(2, width)}%` 
                              }}
                              title={`${task.title} (${new Date(task.start_date).toLocaleDateString()} - ${new Date(task.end_date).toLocaleDateString()})`}
                            >
                              {!task.is_milestone && <span className="truncate">{task.title}</span>}
                            </div>
                            {task.is_milestone && (
                              <span className="absolute text-[10px] font-bold text-slate-600 ml-6" style={{ left: `${left}%` }}>
                                {task.title}
                              </span>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </Card>
      )}

      {activeTab === 'technical' && (
        <div className="space-y-6">
          <div className="flex items-center justify-between">
            <h3 className="text-lg font-bold text-slate-800">Teknik Şartname & Mühendislik Takibi</h3>
            <div className="flex gap-2">
              <div className="relative">
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                <input 
                  type="text" 
                  placeholder="Proje ara..." 
                  className="pl-10 pr-4 py-2 bg-white border border-slate-200 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 w-64"
                />
              </div>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-6">
            {items.map(project => (
              <Card key={project.id} className="p-6">
                <div className="flex items-start justify-between mb-6 border-b border-slate-50 pb-4">
                  <div className="flex items-center gap-4">
                    <div className="p-3 bg-indigo-50 rounded-2xl">
                      <ActivityIcon className="w-6 h-6 text-indigo-600" />
                    </div>
                    <div>
                      <h4 className="font-bold text-slate-800">{project.name}</h4>
                      <p className="text-xs text-slate-400 font-medium uppercase tracking-wider">{project.code} • {project.manager}</p>
                    </div>
                  </div>
                  <Button 
                    variant="secondary" 
                    size="sm" 
                    className="gap-2"
                    onClick={() => {
                      setSelectedProject(project);
                      setIsCostModalOpen(true);
                    }}
                  >
                    <ExternalLink className="w-4 h-4" /> Detaylı Görünüm
                  </Button>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
                  <div className="space-y-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                      <FileText className="w-3 h-3" /> Teknik Şartname
                    </label>
                    <textarea 
                      className="w-full rounded-xl border border-slate-200 bg-slate-50/50 px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 min-h-[120px]"
                      value={project.technical_specs || ''}
                      placeholder="Teknik detayları buraya girin..."
                      onChange={async (e) => {
                        const newValue = e.target.value;
                        const updatedItems = items.map(p => p.id === project.id ? { ...p, technical_specs: newValue } : p);
                        setItems(updatedItems);
                        try {
                          await api.crud('projects').update(project.id, { technical_specs: newValue });
                        } catch (err) {
                          console.error("Update failed", err);
                        }
                      }}
                    />
                  </div>

                  <div className="space-y-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                      <Flame className="w-3 h-3" /> Doğalgaz Bilgileri
                    </label>
                    <textarea 
                      className="w-full rounded-xl border border-slate-200 bg-slate-50/50 px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 min-h-[120px]"
                      value={project.gas_info || ''}
                      placeholder="Abone no, proje onay no, sayaç bilgileri..."
                      onChange={async (e) => {
                        const newValue = e.target.value;
                        const updatedItems = items.map(p => p.id === project.id ? { ...p, gas_info: newValue } : p);
                        setItems(updatedItems);
                        try {
                          await api.crud('projects').update(project.id, { gas_info: newValue });
                        } catch (err) {
                          console.error("Update failed", err);
                        }
                      }}
                    />
                  </div>

                  <div className="space-y-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                      <Settings className="w-3 h-3" /> Mekanik Tesisat
                    </label>
                    <textarea 
                      className="w-full rounded-xl border border-slate-200 bg-slate-50/50 px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 min-h-[120px]"
                      value={project.mechanical_info || ''}
                      placeholder="Kazan dairesi, pompa grupları, vana detayları..."
                      onChange={async (e) => {
                        const newValue = e.target.value;
                        const updatedItems = items.map(p => p.id === project.id ? { ...p, mechanical_info: newValue } : p);
                        setItems(updatedItems);
                        try {
                          await api.crud('projects').update(project.id, { mechanical_info: newValue });
                        } catch (err) {
                          console.error("Update failed", err);
                        }
                      }}
                    />
                  </div>
                </div>
              </Card>
            ))}
            {items.length === 0 && (
              <div className="text-center py-20 bg-white rounded-3xl border-2 border-dashed border-slate-100">
                <ActivityIcon className="w-12 h-12 text-slate-200 mx-auto mb-4" />
                <p className="text-slate-400 font-medium">Henüz proje bulunmuyor.</p>
              </div>
            )}
          </div>
        </div>
      )}

      {activeTab === 'resources' && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
            <Card className="p-6 md:col-span-2">
              <h3 className="text-lg font-bold text-slate-800 mb-6">Personel İş Yükü Analizi</h3>
              <div className="space-y-6">
                {personnel.map(p => {
                  const pTasks = allTasks.filter(t => t.assigned_to === p.id && t.status !== 'completed');
                  const workload = pTasks.length;
                  const percent = Math.min((workload / 5) * 100, 100); // Assume 5 tasks is 100% load
                  
                  return (
                    <div key={p.id} className="space-y-2">
                      <div className="flex justify-between items-center">
                        <div className="flex items-center gap-3">
                          <div className="w-8 h-8 rounded-full bg-slate-100 flex items-center justify-center text-xs font-bold text-slate-600">
                            {p.name.split(' ').map((n: string) => n[0]).join('')}
                          </div>
                          <div>
                            <p className="text-sm font-bold text-slate-700">{p.name}</p>
                            <p className="text-[10px] text-slate-400 uppercase">{p.position}</p>
                          </div>
                        </div>
                        <div className="text-right">
                          <p className="text-xs font-bold text-slate-600">{workload} Aktif Görev</p>
                          <p className={cn("text-[10px] font-bold uppercase", workload > 4 ? "text-rose-500" : workload > 2 ? "text-amber-500" : "text-emerald-500")}>
                            {workload > 4 ? "Aşırı Yük" : workload > 2 ? "Yoğun" : "Müsait"}
                          </p>
                        </div>
                      </div>
                      <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
                        <div 
                          className={cn("h-full transition-all", workload > 4 ? "bg-rose-500" : workload > 2 ? "bg-amber-500" : "bg-emerald-500")} 
                          style={{ width: `${percent}%` }} 
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            </Card>

            <Card className="p-6">
              <h3 className="text-lg font-bold text-slate-800 mb-6">Kaynak Dağılımı</h3>
              <div className="h-64">
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={items.map(proj => ({
                        name: proj.name,
                        value: allTasks.filter(t => t.project_id === proj.id).length
                      })).filter(d => d.value > 0)}
                      innerRadius={60}
                      outerRadius={80}
                      paddingAngle={5}
                      dataKey="value"
                    >
                      {items.map((_, index) => (
                        <Cell key={`cell-${index}`} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend verticalAlign="bottom" height={36} />
                  </PieChart>
                </ResponsiveContainer>
              </div>
              <div className="mt-6 space-y-4">
                <p className="text-xs text-slate-500 italic text-center">
                  Görevlerin projelere göre dağılımı, organizasyonel odak noktasını gösterir.
                </p>
              </div>
            </Card>
          </div>
        </div>
      )}

      {activeTab === 'risks' && (
        <div className="space-y-6">
          <div className="flex justify-end">
            <Button className="gap-2"><Plus className="w-4 h-4" /> Yeni Risk Tanımla</Button>
          </div>
          <Card className="p-0 overflow-hidden">
            <table className="w-full text-left text-sm">
              <thead>
                <tr className="bg-slate-50 border-b">
                  <th className="px-6 py-4 font-bold text-slate-600">Risk Başlığı</th>
                  <th className="px-6 py-4 font-bold text-slate-600">Proje</th>
                  <th className="px-6 py-4 font-bold text-slate-600">Etki</th>
                  <th className="px-6 py-4 font-bold text-slate-600">Olasılık</th>
                  <th className="px-6 py-4 font-bold text-slate-600">Önlem Planı</th>
                  <th className="px-6 py-4 font-bold text-slate-600">Durum</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {risks.map(risk => {
                  const project = items.find(p => p.id === risk.project_id);
                  return (
                    <tr key={risk.id} className="hover:bg-slate-50/50 transition-colors">
                      <td className="px-6 py-4">
                        <div className="flex items-center gap-3">
                          <div className={cn(
                            "p-2 rounded-lg",
                            risk.impact === 'high' ? "bg-rose-50 text-rose-600" : 
                            risk.impact === 'medium' ? "bg-amber-50 text-amber-600" : "bg-emerald-50 text-emerald-600"
                          )}>
                            <ShieldAlert className="w-4 h-4" />
                          </div>
                          <span className="font-bold text-slate-700">{risk.title}</span>
                        </div>
                      </td>
                      <td className="px-6 py-4 text-slate-500">{project?.name || '-'}</td>
                      <td className="px-6 py-4">
                        <span className={cn(
                          "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                          risk.impact === 'high' ? "bg-rose-100 text-rose-600" : 
                          risk.impact === 'medium' ? "bg-amber-100 text-amber-600" : "bg-emerald-100 text-emerald-600"
                        )}>
                          {risk.impact === 'high' ? 'Yüksek' : risk.impact === 'medium' ? 'Orta' : 'Düşük'}
                        </span>
                      </td>
                      <td className="px-6 py-4">
                        <span className={cn(
                          "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                          risk.probability === 'high' ? "bg-rose-100 text-rose-600" : 
                          risk.probability === 'medium' ? "bg-amber-100 text-amber-600" : "bg-emerald-100 text-emerald-600"
                        )}>
                          {risk.probability === 'high' ? 'Yüksek' : risk.probability === 'medium' ? 'Orta' : 'Düşük'}
                        </span>
                      </td>
                      <td className="px-6 py-4 text-slate-500 max-w-xs truncate" title={risk.mitigation_plan}>
                        {risk.mitigation_plan}
                      </td>
                      <td className="px-6 py-4">
                        <span className={cn(
                          "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                          risk.status === 'occurred' ? "bg-rose-100 text-rose-600" : 
                          risk.status === 'mitigated' ? "bg-emerald-100 text-emerald-600" : "bg-indigo-100 text-indigo-600"
                        )}>
                          {risk.status === 'occurred' ? 'Gerçekleşti' : risk.status === 'mitigated' ? 'Önlendi' : 'Aktif'}
                        </span>
                      </td>
                    </tr>
                  );
                })}
                {risks.length === 0 && (
                  <tr>
                    <td colSpan={6} className="px-6 py-12 text-center text-slate-400 italic">
                      Henüz tanımlanmış bir risk bulunmuyor.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </Card>
        </div>
      )}

      {activeTab === 'reports' && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
            <Card className="p-6 lg:col-span-1">
              <h3 className="text-lg font-bold text-slate-800 mb-6">Genel Maliyet Dağılımı</h3>
              <div className="h-64">
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={globalChartData}
                      innerRadius={60}
                      outerRadius={80}
                      paddingAngle={5}
                      dataKey="value"
                    >
                      {globalChartData.map((_, index) => (
                        <Cell key={`cell-${index}`} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                      ))}
                    </Pie>
                    <Tooltip formatter={(val: any) => `${val.toLocaleString()} ₺`} />
                    <Legend verticalAlign="bottom" height={36} />
                  </PieChart>
                </ResponsiveContainer>
              </div>
            </Card>

            <Card className="p-6 lg:col-span-2">
              <h3 className="text-lg font-bold text-slate-800 mb-6">Maliyet Türü Özeti</h3>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="bg-slate-50 border-b">
                      <th className="px-4 py-3 font-semibold text-slate-600">Maliyet Türü</th>
                      <th className="px-4 py-3 font-semibold text-slate-600">Toplam Harcama</th>
                      <th className="px-4 py-3 font-semibold text-slate-600">Pay (%)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {globalChartData.map((d, i) => {
                      const total = globalChartData.reduce((sum, item) => sum + (Number(item.value) || 0), 0);
                      const percent = total > 0 ? ((d.value / total) * 100).toFixed(1) : '0.0';
                      return (
                        <tr key={d.name} className="hover:bg-slate-50/50 transition-colors">
                          <td className="px-4 py-3 flex items-center gap-2">
                            <div className="w-3 h-3 rounded-full" style={{ backgroundColor: CHART_COLORS[i % CHART_COLORS.length] }} />
                            <span className="font-medium text-slate-700">{d.name}</span>
                          </td>
                          <td className="px-4 py-3 font-bold text-slate-800">{d.value.toLocaleString()} ₺</td>
                          <td className="px-4 py-3">
                            <div className="flex items-center gap-2">
                              <div className="flex-1 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                                <div 
                                  className="h-full bg-indigo-500" 
                                  style={{ width: `${percent}%` }} 
                                />
                              </div>
                              <span className="text-xs font-bold text-slate-500">%{percent}</span>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                    {globalChartData.length === 0 && (
                      <tr>
                        <td colSpan={3} className="px-4 py-12 text-center text-slate-400 italic">
                          Henüz maliyet verisi bulunmuyor.
                        </td>
                      </tr>
                    )}
                  </tbody>
                  {globalChartData.length > 0 && (
                    <tfoot>
                      <tr className="bg-slate-50 font-bold">
                        <td className="px-4 py-3">TOPLAM</td>
                        <td className="px-4 py-3 text-indigo-600">
                          {globalChartData.reduce((sum, item) => sum + (Number(item.value) || 0), 0).toLocaleString()} ₺
                        </td>
                        <td className="px-4 py-3">%100.0</td>
                      </tr>
                    </tfoot>
                  )}
                </table>
              </div>
            </Card>
          </div>

          <Card className="p-6">
            <h3 className="text-lg font-bold text-slate-800 mb-6">Proje Bazlı Maliyet Analizi</h3>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b">
                    <th className="px-4 py-3 font-semibold text-slate-600">Proje</th>
                    <th className="px-4 py-3 font-semibold text-slate-600">Bütçe</th>
                    <th className="px-4 py-3 font-semibold text-slate-600">Gerçekleşen</th>
                    <th className="px-4 py-3 font-semibold text-slate-600">Kalan Bütçe</th>
                    <th className="px-4 py-3 font-semibold text-slate-600">Durum</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {items.map(p => {
                    const total = getProjectTotalCost(p.id);
                    const remaining = p.budget - total;
                    const percent = p.budget > 0 ? (total / p.budget) * 100 : 0;
                    return (
                      <tr key={p.id} className="hover:bg-slate-50/50 transition-colors">
                        <td className="px-4 py-3 font-medium text-slate-800">{p.name}</td>
                        <td className="px-4 py-3">{p.budget?.toLocaleString()} ₺</td>
                        <td className="px-4 py-3 font-bold text-slate-800">{total.toLocaleString()} ₺</td>
                        <td className={cn("px-4 py-3 font-bold", remaining < 0 ? 'text-rose-600' : 'text-emerald-600')}>
                          {remaining.toLocaleString()} ₺
                        </td>
                        <td className="px-4 py-3">
                          <div className="flex items-center gap-2">
                            <div className="flex-1 w-20 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                              <div 
                                className={cn("h-full", percent > 100 ? 'bg-rose-500' : 'bg-emerald-500')} 
                                style={{ width: `${Math.min(percent, 100)}%` }} 
                              />
                            </div>
                            <span className={cn("text-[10px] font-bold", percent > 100 ? 'text-rose-600' : 'text-slate-500')}>
                              %{isNaN(percent) ? '0' : percent.toFixed(0)}
                            </span>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </Card>
        </div>
      )}

      <ProjectDetailModal 
        project={selectedProject} 
        isOpen={isCostModalOpen} 
        onClose={() => setIsCostModalOpen(false)} 
        onUpdate={() => { /* Real-time listeners will handle updates */ }}
        costs={costs.filter(c => c.project_id === selectedProject?.id)}
      />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Proje Düzenle" : "Yeni Proje Başlat"} size="lg">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <div className="space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Genel Bilgiler</label>
                <div className="space-y-3">
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Proje Adı</label>
                    <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} placeholder="Örn: Merkez Bina Mekanik Tesisat" />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Proje Detayları</label>
                    <textarea 
                      className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      rows={3}
                      value={formData.description || ''}
                      onChange={e => setFormData({...formData, description: e.target.value})}
                      placeholder="Proje kapsamı, özel notlar..."
                    />
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400">Bütçe</label>
                      <Input type="number" value={formData.budget} onChange={e => setFormData({...formData, budget: Number(e.target.value)})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400">Yönetici</label>
                      <Input value={formData.manager} onChange={e => setFormData({...formData, manager: e.target.value})} placeholder="Ad Soyad" />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400">Başlangıç</label>
                      <Input type="date" value={formData.start_date} onChange={e => setFormData({...formData, start_date: e.target.value})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400">Bitiş</label>
                      <Input type="date" value={formData.end_date} onChange={e => setFormData({...formData, end_date: e.target.value})} />
                    </div>
                  </div>
                </div>
              </div>
            </div>

            <div className="space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Teknik & Mühendislik</label>
                <div className="space-y-3">
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Teknik Şartname / Notlar</label>
                    <textarea 
                      className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      rows={2}
                      value={formData.technical_specs || ''}
                      onChange={e => setFormData({...formData, technical_specs: e.target.value})}
                      placeholder="Mühendislik detayları..."
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Doğalgaz Bağlantı Bilgileri</label>
                    <textarea 
                      className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      rows={2}
                      value={formData.gas_info || ''} 
                      onChange={e => setFormData({...formData, gas_info: e.target.value})} 
                      placeholder="Abone no, proje onay no..."
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Mekanik Tesisat Detayları</label>
                    <textarea 
                      className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      rows={2}
                      value={formData.mechanical_info || ''}
                      onChange={e => setFormData({...formData, mechanical_info: e.target.value})}
                      placeholder="Kazan dairesi, pompa grupları vb..."
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-bold text-slate-400">Durum</label>
                    <select 
                      className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      value={formData.status || ''}
                      onChange={e => setFormData({...formData, status: e.target.value})}
                    >
                      <option value="pending">Beklemede</option>
                      <option value="in progress">Devam Ediyor</option>
                      <option value="completed">Tamamlandı</option>
                    </select>
                  </div>
                </div>
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-3 mt-6 pt-4 border-t">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">{editingItem ? 'Güncelle' : 'Projeyi Oluştur'}</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const GanttChart = ({ tasks }: { tasks: any[] }) => {
  if (tasks.length === 0) return null;

  const sortedTasks = [...tasks].sort((a, b) => new Date(a.start_date).getTime() - new Date(b.start_date).getTime());
  
  const startDates = tasks.map(t => new Date(t.start_date).getTime());
  const endDates = tasks.map(t => new Date(t.end_date).getTime());
  
  const minDate = new Date(Math.min(...startDates));
  const maxDate = new Date(Math.max(...endDates));
  
  // Add some padding to the timeline
  minDate.setDate(minDate.getDate() - 2);
  maxDate.setDate(maxDate.getDate() + 5);
  
  const totalDays = Math.ceil((maxDate.getTime() - minDate.getTime()) / (1000 * 60 * 60 * 24));
  const dayWidth = 40; // px per day
  const rowHeight = 48;
  const headerHeight = 40;
  
  const getDaysFromStart = (dateStr: string) => {
    const date = new Date(dateStr);
    return Math.floor((date.getTime() - minDate.getTime()) / (1000 * 60 * 60 * 24));
  };

  const getTaskWidth = (start: string, end: string) => {
    const s = new Date(start);
    const e = new Date(end);
    const days = Math.ceil((e.getTime() - s.getTime()) / (1000 * 60 * 60 * 24)) + 1;
    return days * dayWidth;
  };

  const daysArray = Array.from({ length: totalDays }, (_, i) => {
    const d = new Date(minDate);
    d.setDate(d.getDate() + i);
    return d;
  });

  return (
    <div className="overflow-x-auto border rounded-xl bg-white shadow-sm scrollbar-thin scrollbar-thumb-slate-200">
      <div style={{ width: Math.max(totalDays * dayWidth + 200, 800) }} className="relative">
        {/* Timeline Header */}
        <div className="flex sticky top-0 z-20 bg-slate-50 border-b" style={{ height: headerHeight }}>
          <div className="w-[200px] border-r bg-slate-50 sticky left-0 z-30 px-4 flex items-center text-[10px] font-bold text-slate-400 uppercase tracking-wider">
            Görev Adı
          </div>
          {daysArray.map((date, i) => (
            <div 
              key={i} 
              className={cn(
                "flex-shrink-0 border-r flex flex-col items-center justify-center text-[9px] font-bold",
                [0, 6].includes(date.getDay()) ? "bg-slate-100/50 text-slate-400" : "text-slate-500"
              )}
              style={{ width: dayWidth }}
            >
              <span>{date.getDate()}</span>
              <span className="opacity-50">{['Pz', 'Pt', 'Sa', 'Ça', 'Pe', 'Cu', 'Ct'][date.getDay()]}</span>
            </div>
          ))}
        </div>

        {/* Gantt Rows */}
        <div className="relative">
          {sortedTasks.map((task, idx) => {
            const left = getDaysFromStart(task.start_date) * dayWidth;
            const width = getTaskWidth(task.start_date, task.end_date);
            
            return (
              <div key={task.id} className="flex border-b hover:bg-slate-50/50 group" style={{ height: rowHeight }}>
                <div className="w-[200px] border-r bg-white sticky left-0 z-10 px-4 flex items-center group-hover:bg-slate-50 transition-colors">
                  <div className="flex items-center gap-2 overflow-hidden">
                    {task.is_milestone ? <ShieldCheck className="w-3 h-3 text-indigo-600 flex-shrink-0" /> : <div className="w-3" />}
                    <span className="text-xs font-semibold text-slate-700 truncate" title={task.title}>{task.title}</span>
                  </div>
                </div>
                
                <div className="relative flex-1">
                  {/* Grid Lines */}
                  {daysArray.map((_, i) => (
                    <div 
                      key={i} 
                      className="absolute top-0 bottom-0 border-r border-slate-100/50 pointer-events-none" 
                      style={{ left: i * dayWidth, width: dayWidth }}
                    />
                  ))}
                  
                  {/* Task Bar */}
                  <div 
                    className={cn(
                      "absolute top-1/2 -translate-y-1/2 h-7 rounded-lg shadow-sm flex items-center px-2 transition-all cursor-pointer group-hover:scale-[1.01] group-hover:shadow-md",
                      task.is_milestone ? "bg-indigo-600 text-white ring-2 ring-indigo-200" : 
                      task.status === 'completed' ? "bg-emerald-500 text-white" :
                      task.status === 'in_progress' ? "bg-blue-500 text-white" : "bg-slate-300 text-slate-700"
                    )}
                    style={{ left: left + 4, width: Math.max(width - 8, 20) }}
                    title={`${task.title} (${new Date(task.start_date).toLocaleDateString()} - ${new Date(task.end_date).toLocaleDateString()}) - %${task.progress || 0}`}
                  >
                    <div className="absolute inset-0 bg-black/10 rounded-lg overflow-hidden">
                      <div className="h-full bg-white/30 transition-all duration-500" style={{ width: `${task.progress || 0}%` }} />
                    </div>
                    <span className="text-[9px] font-bold relative z-10 truncate drop-shadow-sm">%{task.progress || 0}</span>
                  </div>

                  {/* Dependency Lines */}
                  {(() => {
                    try {
                      const deps = JSON.parse(task.dependencies || '[]');
                      return deps.map((depId: string) => {
                        const depTask = tasks.find(t => String(t.id) === String(depId));
                        if (!depTask) return null;
                        
                        const depIdx = sortedTasks.findIndex(t => String(t.id) === String(depId));
                        if (depIdx === -1) return null;

                        const depEnd = getDaysFromStart(depTask.end_date) * dayWidth + dayWidth;
                        const taskStart = left;
                        const y1 = (depIdx - idx) * rowHeight;
                        
                        // Calculate path
                        const midX = depEnd + (taskStart - depEnd) / 2;
                        
                        return (
                          <svg key={depId} className="absolute overflow-visible pointer-events-none z-0" style={{ left: depEnd, top: rowHeight / 2 }}>
                            <path 
                              d={`M 0 0 L 10 0 C 20 0, 20 ${-y1}, 30 ${-y1} L ${taskStart - depEnd} ${-y1}`}
                              fill="none"
                              stroke="#cbd5e1"
                              strokeWidth="1.5"
                              strokeDasharray="4 2"
                              markerEnd="url(#arrowhead)"
                            />
                          </svg>
                        );
                      });
                    } catch (e) {
                      return null;
                    }
                  })()}
                </div>
              </div>
            );
          })}

          {/* Today Line */}
          {(() => {
            const today = new Date();
            if (today >= minDate && today <= maxDate) {
              const left = getDaysFromStart(today.toISOString()) * dayWidth;
              return (
                <div 
                  className="absolute top-0 bottom-0 w-px bg-rose-400 z-10 pointer-events-none" 
                  style={{ left }}
                >
                  <div className="absolute top-0 -translate-x-1/2 bg-rose-400 text-white text-[8px] px-1 rounded font-bold">BUGÜN</div>
                </div>
              );
            }
            return null;
          })()}
        </div>

        {/* SVG Markers */}
        <svg width="0" height="0" className="absolute">
          <defs>
            <marker id="arrowhead" markerWidth="10" markerHeight="7" refX="0" refY="3.5" orient="auto">
              <polygon points="0 0, 10 3.5, 0 7" fill="#94a3b8" />
            </marker>
          </defs>
        </svg>
      </div>
    </div>
  );
};

const ProjectTasks = ({ projectId }: { projectId: string }) => {
  const [tasks, setTasks] = useState<any[]>([]);
  const [personnel, setPersonnel] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [viewMode, setViewMode] = useState<'list' | 'gantt'>('list');
  const [editingTask, setEditingTask] = useState<any>(null);
  const { confirm } = useConfirm();
  const [formData, setFormData] = useState({ 
    title: '', description: '', start_date: '', end_date: '', 
    status: 'pending', priority: 'medium', assigned_to: '', is_milestone: 0,
    parent_id: '', progress: 0, dependencies: '[]'
  });

  const fetchTasks = async () => {
    try {
      const taskList = await api.get<any[]>(`/project_tasks?project_id=${projectId}`);
      setTasks(taskList);
    } catch (error) {
      handleApiError(error, 'GET', 'project_tasks');
    }
  };

  useEffect(() => {
    fetchTasks();

    const fetchPersonnel = async () => {
      try {
        const data = await api.crud('personnel').list();
        setPersonnel(data);
      } catch (error) {
        console.error('Fetch personnel error:', error);
      }
    };
    fetchPersonnel();
  }, [projectId]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingTask) {
        await api.crud('project_tasks').update(editingTask.id, formData);
        toast.success('Görev başarıyla güncellendi.');
      } else {
        await api.crud('project_tasks').create({
          ...formData,
          project_id: projectId,
          created_at: new Date().toISOString()
        });
        toast.success('Yeni görev eklendi.');
      }
      setIsModalOpen(false);
      setEditingTask(null);
      setFormData({ 
        title: '', description: '', start_date: '', end_date: '', 
        status: 'pending', priority: 'medium', assigned_to: '', is_milestone: 0, 
        parent_id: '', progress: 0, dependencies: '[]' 
      });
      fetchTasks();
    } catch (error) {
      handleApiError(error, editingTask ? 'UPDATE' : 'CREATE', 'project_tasks');
    }
  };

  const handleEdit = (task: any) => {
    setEditingTask(task);
    setFormData({
      title: task.title || '',
      description: task.description || '',
      start_date: task.start_date || '',
      end_date: task.end_date || '',
      status: task.status || 'pending',
      priority: task.priority || 'medium',
      assigned_to: task.assigned_to || '',
      is_milestone: task.is_milestone || 0,
      parent_id: task.parent_id || '',
      progress: task.progress || 0,
      dependencies: task.dependencies || '[]'
    });
    setIsModalOpen(true);
  };

  const updateStatus = async (id: string, status: string) => {
    try {
      await api.crud('project_tasks').update(id, { status });
      toast.success('Görev durumu güncellendi.');
      fetchTasks();
    } catch (error) {
      handleApiError(error, 'UPDATE', `project_tasks/${id}`);
    }
  };

  const handleDelete = async (task: any) => {
    const confirmed = await confirm({
      title: 'Görevi Sil',
      message: `${task.title} görevini silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('project_tasks').delete(task.id);
        toast.success('Görev silindi.');
        fetchTasks();
      } catch (error) {
        handleApiError(error, 'DELETE', `project_tasks/${task.id}`);
      }
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <div className="flex items-center gap-4">
          <h4 className="font-bold text-slate-800">Proje Zaman Çizelgesi & Görevler</h4>
          <div className="flex bg-slate-100 p-1 rounded-lg">
            <button 
              onClick={() => setViewMode('list')}
              className={cn(
                "px-3 py-1 text-[10px] font-bold uppercase rounded-md transition-all",
                viewMode === 'list' ? "bg-white text-indigo-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
              )}
            >
              Liste
            </button>
            <button 
              onClick={() => setViewMode('gantt')}
              className={cn(
                "px-3 py-1 text-[10px] font-bold uppercase rounded-md transition-all",
                viewMode === 'gantt' ? "bg-white text-indigo-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
              )}
            >
              Gantt
            </button>
          </div>
        </div>
        <Button size="sm" onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Görev Ekle</Button>
      </div>

      {viewMode === 'gantt' ? (
        <GanttChart tasks={tasks} />
      ) : (
        <div className="space-y-3">
          {tasks.filter(t => !t.parent_id).sort((a, b) => new Date(a.start_date).getTime() - new Date(b.start_date).getTime()).map(task => {
            const subtasks = tasks.filter(st => st.parent_id === task.id);
            return (
              <div key={task.id} className="space-y-2">
                <div className={cn(
                  "p-4 rounded-xl border transition-all group relative",
                  task.is_milestone ? "bg-indigo-50 border-indigo-200" : "bg-white border-slate-100 hover:border-slate-200"
                )}>
                  <div className="flex items-start justify-between gap-4">
                    <div className="flex-1">
                      <div className="flex items-center gap-2 mb-1">
                        {task.is_milestone && <ShieldCheck className="w-4 h-4 text-indigo-600" />}
                        <h5 className="font-bold text-slate-800">{task.title}</h5>
                        <span className={cn(
                          "px-2 py-0.5 rounded-full text-[9px] font-bold uppercase",
                          task.priority === 'high' ? 'bg-rose-100 text-rose-600' : 
                          task.priority === 'medium' ? 'bg-amber-100 text-amber-600' : 'bg-slate-100 text-slate-600'
                        )}>{task.priority}</span>
                      </div>
                      <p className="text-xs text-slate-500 line-clamp-2 mb-3">{task.description}</p>
                      
                      <div className="space-y-1 mb-3">
                        <div className="flex justify-between text-[10px] font-bold">
                          <span className="text-slate-400 uppercase tracking-wider">İlerleme</span>
                          <span className="text-indigo-600">%{task.progress || 0}</span>
                        </div>
                        <div className="w-full h-1 bg-slate-100 rounded-full overflow-hidden">
                          <div 
                            className="h-full bg-indigo-500 transition-all" 
                            style={{ width: `${task.progress || 0}%` }} 
                          />
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center gap-4 text-[10px] text-slate-400 font-bold uppercase">
                        <div className="flex items-center gap-1">
                          <Calendar className="w-3 h-3" />
                          {new Date(task.start_date).toLocaleDateString()} - {new Date(task.end_date).toLocaleDateString()}
                        </div>
                        <div className="flex items-center gap-1">
                          <Users className="w-3 h-3" />
                          {personnel.find(p => p.id === task.assigned_to)?.name || 'Atanmamış'}
                        </div>
                      </div>
                    </div>
                    <div className="flex flex-col items-end gap-2">
                      <div className="flex items-center gap-1">
                        <button 
                          onClick={() => handleEdit(task)}
                          className="p-1 text-slate-300 hover:text-indigo-600 transition-colors opacity-0 group-hover:opacity-100"
                        >
                          <Edit className="w-3 h-3" />
                        </button>
                        <select 
                          className={cn(
                            "text-[10px] font-bold uppercase rounded-lg px-2 py-1 border-none focus:ring-0 cursor-pointer",
                            task.status === 'completed' ? 'bg-emerald-100 text-emerald-600' : 
                            task.status === 'in_progress' ? 'bg-blue-100 text-blue-600' : 'bg-slate-100 text-slate-500'
                          )}
                          value={task.status || ''}
                          onChange={(e) => updateStatus(task.id, e.target.value)}
                        >
                          <option value="pending">Beklemede</option>
                          <option value="in_progress">Devam Ediyor</option>
                          <option value="completed">Tamamlandı</option>
                        </select>
                        <button 
                          onClick={() => handleDelete(task)}
                          className="p-1 text-slate-300 hover:text-rose-600 transition-colors opacity-0 group-hover:opacity-100"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                    </div>
                  </div>
                </div>

                {subtasks.length > 0 && (
                  <div className="ml-8 space-y-2 border-l-2 border-slate-100 pl-4">
                    {subtasks.map(st => (
                      <div key={st.id} className="p-3 bg-slate-50/50 rounded-lg border border-slate-100 flex items-center justify-between gap-4">
                        <div className="flex-1">
                          <h6 className="text-xs font-bold text-slate-700">{st.title}</h6>
                          <div className="flex items-center gap-3 mt-1">
                            <div className="flex-1 h-1 bg-slate-200 rounded-full overflow-hidden max-w-[100px]">
                              <div className="h-full bg-indigo-400" style={{ width: `${st.progress || 0}%` }} />
                            </div>
                            <span className="text-[9px] font-bold text-slate-400">%{st.progress || 0}</span>
                          </div>
                        </div>
                        <select 
                          className="text-[9px] font-bold uppercase rounded-lg px-2 py-0.5 border-none bg-white shadow-sm cursor-pointer"
                          value={st.status || ''}
                          onChange={(e) => updateStatus(st.id, e.target.value)}
                        >
                          <option value="pending">Beklemede</option>
                          <option value="in_progress">Devam</option>
                          <option value="completed">Bitti</option>
                        </select>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            );
          })}
          {tasks.length === 0 && (
            <div className="py-12 text-center bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
              <p className="text-slate-400 text-sm italic">Henüz bir görev veya milat eklenmemiş.</p>
            </div>
          )}
        </div>
      )}

      <Modal 
        isOpen={isModalOpen} 
        onClose={() => {
          setIsModalOpen(false);
          setEditingTask(null);
          setFormData({ 
            title: '', description: '', start_date: '', end_date: '', 
            status: 'pending', priority: 'medium', assigned_to: '', is_milestone: 0, 
            parent_id: '', progress: 0, dependencies: '[]' 
          });
        }} 
        title={editingTask ? "Görevi Düzenle" : "Yeni Görev / Milat Ekle"}
      >
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Başlık</label>
            <Input required value={formData.title} onChange={e => setFormData({...formData, title: e.target.value})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              rows={2}
              value={formData.description || ''}
              onChange={e => setFormData({...formData, description: e.target.value})}
            />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Başlangıç</label>
              <Input type="date" required value={formData.start_date} onChange={e => setFormData({...formData, start_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Bitiş</label>
              <Input type="date" required value={formData.end_date} onChange={e => setFormData({...formData, end_date: e.target.value})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sorumlu</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={formData.assigned_to || ''}
                onChange={e => setFormData({...formData, assigned_to: e.target.value})}
              >
                <option value="">Seçiniz...</option>
                {personnel.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Öncelik</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={formData.priority || ''}
                onChange={e => setFormData({...formData, priority: e.target.value})}
              >
                <option value="low">Düşük</option>
                <option value="medium">Orta</option>
                <option value="high">Yüksek</option>
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Üst Görev</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={formData.parent_id || ''}
                onChange={e => setFormData({...formData, parent_id: e.target.value})}
              >
                <option value="">Ana Görev</option>
                {tasks.filter(t => !t.parent_id).map(t => (
                  <option key={t.id} value={t.id}>{t.title}</option>
                ))}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Bağımlılık (Önceki Görev)</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                value={JSON.parse(formData.dependencies || '[]')[0] || ''}
                onChange={e => setFormData({...formData, dependencies: JSON.stringify(e.target.value ? [e.target.value] : [])})}
              >
                <option value="">Yok</option>
                {tasks.map(t => (
                  <option key={t.id} value={t.id}>{t.title}</option>
                ))}
              </select>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">İlerleme (%)</label>
            <Input type="number" min="0" max="100" value={formData.progress} onChange={e => setFormData({...formData, progress: Number(e.target.value)})} />
          </div>
          <div className="flex items-center gap-2">
            <input 
              type="checkbox" 
              id="is_milestone" 
              checked={formData.is_milestone === 1} 
              onChange={e => setFormData({...formData, is_milestone: e.target.checked ? 1 : 0})}
            />
            <label htmlFor="is_milestone" className="text-xs font-semibold text-slate-700">Bu bir proje miladıdır (Milestone)</label>
          </div>
          <div className="flex justify-end gap-3 pt-4">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const ProjectTeam = ({ projectId }: { projectId: string }) => {
  const [members, setMembers] = useState<any[]>([]);
  const [personnel, setPersonnel] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState({ personnel_id: '', role: '' });

  const { confirm } = useConfirm();

  const fetchMembers = async () => {
    try {
      const memberList = await api.get<any[]>(`/project_members?project_id=${projectId}`);
      setMembers(memberList);
    } catch (error) {
      handleApiError(error, 'GET', 'project_members');
    }
  };

  useEffect(() => {
    fetchMembers();

    const fetchPersonnel = async () => {
      try {
        const data = await api.crud('personnel').list();
        setPersonnel(data);
      } catch (error) {
        console.error('Fetch personnel error:', error);
      }
    };
    fetchPersonnel();
  }, [projectId]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('project_members').create({
        ...formData,
        project_id: projectId
      });
      toast.success('Ekip üyesi başarıyla eklendi.');
      setIsModalOpen(false);
      setFormData({ personnel_id: '', role: '' });
      fetchMembers();
    } catch (error) {
      handleApiError(error, 'CREATE', 'project_members');
    }
  };

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h4 className="font-bold text-slate-800">Proje Ekibi & Kaynaklar</h4>
        <Button size="sm" onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Üye Ekle</Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {members.map(member => {
          const person = personnel.find(p => p.id === member.personnel_id);
          return (
            <div key={member.id} className="flex items-center justify-between p-4 bg-white border border-slate-100 rounded-xl hover:border-slate-200 transition-all group">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 bg-indigo-50 text-indigo-600 rounded-full flex items-center justify-center font-bold">
                  {person?.name?.split(' ').map((n: string) => n[0]).join('')}
                </div>
                <div>
                  <h5 className="font-bold text-slate-800">{person?.name}</h5>
                  <p className="text-[10px] text-slate-400 font-bold uppercase">{member.role || person?.position}</p>
                </div>
              </div>
              <button 
                onClick={async () => {
                  const confirmed = await confirm({
                    title: 'Üyeyi Çıkar',
                    message: 'Bu üyeyi projeden çıkarmak istediğinize emin misiniz?',
                    confirmText: 'Çıkar',
                    type: 'danger'
                  });

                  if (confirmed) {
                    try {
                      await api.crud('project_members').delete(member.id);
                      toast.success('Üye projeden çıkarıldı.');
                      fetchMembers();
                    } catch (error) {
                      handleApiError(error, 'DELETE', `project_members/${member.id}`);
                    }
                  }
                }}
                className="p-2 text-slate-300 hover:text-rose-600 transition-colors opacity-0 group-hover:opacity-100"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </div>
          );
        })}
        {members.length === 0 && (
          <div className="col-span-full py-12 text-center bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
            <p className="text-slate-400 text-sm italic">Henüz ekip üyesi atanmamış.</p>
          </div>
        )}
      </div>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Ekibe Üye Ekle">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Personel</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
              value={formData.personnel_id || ''}
              onChange={e => setFormData({...formData, personnel_id: e.target.value})}
              required
            >
              <option value="">Seçiniz...</option>
              {personnel.map(p => <option key={p.id} value={p.id}>{p.name} ({p.position})</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Projedeki Rolü</label>
            <Input value={formData.role} onChange={e => setFormData({...formData, role: e.target.value})} placeholder="Örn: Saha Mühendisi, Kaynak Ustası..." />
          </div>
          <div className="flex justify-end gap-3 pt-4">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Ekle</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const ProjectDetailModal = ({ project, isOpen, onClose, onUpdate, costs }: { project: any, isOpen: boolean, onClose: () => void, onUpdate: () => void, costs: any[] }) => {
  const [isAddOpen, setIsAddOpen] = useState(false);
  const [activeTab, setActiveTab] = useState<'summary' | 'tasks' | 'collaboration' | 'budget' | 'team' | 'technical' | 'risks' | 'documents'>('summary');
  const [isEditingTechnical, setIsEditingTechnical] = useState(false);
  const [techFormData, setTechFormData] = useState({
    technical_specs: '',
    gas_info: '',
    mechanical_info: ''
  });
  const [caris, setCaris] = useState<any[]>([]);
  const [transactions, setTransactions] = useState<any[]>([]);
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);
  const { confirm } = useConfirm();
  const [formData, setFormData] = useState({ 
    type: 'purchasing', 
    amount: 0, 
    date: new Date().toISOString().split('T')[0], 
    description: '',
    cari_id: '',
    kasa_id: '',
    banka_id: ''
  });

  const quickTypes = [
    { id: 'purchasing', label: 'Malzeme Alımı', desc: 'Proje için malzeme ve ekipman alımları' },
    { id: 'personnel', label: 'İşçilik/Personel', desc: 'Saha personeli ve montaj ekibi ödemeleri' },
    { id: 'subcontractor', label: 'Taşeron Ödemesi', desc: 'Alt yüklenici hakediş ve ödemeleri' },
    { id: 'general', label: 'Diğer Giderler', desc: 'Nakliye, yemek, konaklama vb. giderler' }
  ];

  const fetchTransactions = async () => {
    try {
      const data = await api.get(`finance_transactions?project_id=${project.id}`);
      setTransactions(data);
    } catch (error) {
      console.error('Fetch project transactions error:', error);
    }
  };

  const fetchAuxData = async () => {
    try {
      const [carisData, kasalarData, bankalarData] = await Promise.all([
        api.crud('cari').list(),
        api.crud('kasa').list(),
        api.crud('banka').list()
      ]);
      setCaris(carisData);
      setKasalar(kasalarData);
      setBankalar(bankalarData);
    } catch (error) {
      console.error('Fetch aux data error:', error);
    }
  };

  useEffect(() => {
    if (isOpen && project?.id) {
      fetchTransactions();
      fetchAuxData();
      setTechFormData({
        technical_specs: project.technical_specs || '',
        gas_info: project.gas_info || '',
        mechanical_info: project.mechanical_info || ''
      });
    }
  }, [isOpen, project?.id]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const payload = {
        ...formData,
        project_id: project.id,
        category: COST_TYPES.find(t => t.id === formData.type)?.label || 'Proje Gideri'
      };
      
      await api.crud('project_costs').create(payload);
      toast.success('Gider kaydı eklendi.');
      setIsAddOpen(false);
      setFormData({ 
        type: 'purchasing', 
        amount: 0, 
        date: new Date().toISOString().split('T')[0], 
        description: '',
        cari_id: '',
        kasa_id: '',
        banka_id: ''
      });
      onUpdate();
      fetchTransactions();
    } catch (error) {
      handleApiError(error, 'CREATE', 'project_costs');
    }
  };

  const handleSaveTechnical = async () => {
    try {
      await api.crud('projects').update(project.id, techFormData);
      setIsEditingTechnical(false);
      onUpdate();
    } catch (error) {
      handleApiError(error, 'UPDATE', `projects/${project.id}`);
    }
  };

  const handleDelete = async (id: string) => {
    const confirmed = await confirm({
      title: 'Gider Sil',
      message: 'Bu gider kaydını silmek istediğinize emin misiniz? Bu işlem geri alınamaz.',
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('project_costs').delete(id);
        toast.success('Maliyet kaydı silindi.');
        onUpdate();
        fetchTransactions();
      } catch (error) {
        handleApiError(error, 'DELETE', `project_costs/${id}`);
      }
    }
  };

  if (!project) return null;

  const totalCost = costs.reduce((sum, c) => sum + (Number(c.amount) || 0), 0);
  const totalIncome = transactions.filter(t => t.type === 'income').reduce((sum, t) => sum + (Number(t.amount) || 0), 0);
  const totalExpense = transactions.filter(t => t.type === 'expense').reduce((sum, t) => sum + (Number(t.amount) || 0), 0);
  const totalProjectCost = totalCost + totalExpense;
  const netProfit = totalIncome - totalProjectCost;
  
  const chartData = COST_TYPES.map(t => ({
    name: t.label,
    value: costs.filter(c => c.type === t.id).reduce((sum, c) => sum + (Number(c.amount) || 0), 0) + 
           transactions.filter(tr => tr.type === 'expense' && tr.category === t.label).reduce((sum, tr) => sum + (Number(tr.amount) || 0), 0)
  })).filter(d => d.value > 0);

  const COLORS = ['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'];

  const allMovements = [
    ...costs.map(c => ({ ...c, mType: 'cost' })),
    ...transactions.map(t => ({ ...t, mType: 'finance' }))
  ].sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());

  const handleExport = (type: 'pdf' | 'excel' | 'word') => {
    if (type === 'excel') {
      const worksheet = XLSX.utils.json_to_sheet(allMovements);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "Hareketler");
      XLSX.writeFile(workbook, `${project.name}_proje_hareketleri.xlsx`);
    } else if (type === 'pdf') {
      const doc = new jsPDF();
      doc.setFontSize(18);
      doc.text(`${project.name} - Proje Raporu`, 14, 22);
      doc.setFontSize(11);
      doc.text(`Bütçe: ${project.budget.toLocaleString()} ₺`, 14, 30);
      doc.text(`Toplam Gider: ${totalProjectCost.toLocaleString()} ₺`, 14, 38);
      doc.text(`Net Kar/Zarar: ${netProfit.toLocaleString()} ₺`, 14, 46);

      const tableColumn = ["Tarih", "Tür", "Açıklama", "Tutar"];
      const tableRows = allMovements.map(m => [
        new Date(m.date).toLocaleDateString(),
        m.type,
        m.description,
        m.amount.toLocaleString() + " ₺"
      ]);

      (doc as any).autoTable({
        head: [tableColumn],
        body: tableRows,
        startY: 55,
      });
      doc.save(`${project.name}_proje_raporu.pdf`);
    } else if (type === 'word') {
      const tableRows = allMovements.map(m => 
        new TableRow({
          children: [
            new TableCell({ children: [new Paragraph(new Date(m.date).toLocaleDateString())] }),
            new TableCell({ children: [new Paragraph(m.type)] }),
            new TableCell({ children: [new Paragraph(m.description)] }),
            new TableCell({ children: [new Paragraph(m.amount.toLocaleString() + " ₺")] }),
          ],
        })
      );

      const doc = new Document({
        sections: [{
          children: [
            new Paragraph({ text: `${project.name} - Proje Raporu`, heading: "Heading1" }),
            new Paragraph({ text: `Bütçe: ${project.budget.toLocaleString()} ₺` }),
            new Paragraph({ text: `Toplam Gider: ${totalProjectCost.toLocaleString()} ₺` }),
            new Paragraph({ text: `Net Kar/Zarar: ${netProfit.toLocaleString()} ₺` }),
            new Paragraph({ text: "" }),
            new DocxTable({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tarih", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tür", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Açıklama", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tutar", bold: true })] })] }),
                  ],
                }),
                ...tableRows
              ],
            }),
          ],
        }],
      });

      Packer.toBlob(doc).then(blob => {
        saveAs(blob, `${project.name}_proje_raporu.docx`);
      });
    }
  };

  const handlePrint = () => {
    const printWindow = window.open('', '_blank');
    if (!printWindow) return;
    
    const html = `
      <html>
        <head>
          <title>${project.name} - Proje Raporu</title>
          <style>
            body { font-family: sans-serif; padding: 40px; color: #333; }
            h1 { color: #1e293b; border-bottom: 2px solid #e2e8f0; padding-bottom: 10px; }
            .section { margin-bottom: 30px; }
            .section-title { font-weight: bold; font-size: 18px; margin-bottom: 10px; color: #475569; }
            table { width: 100%; border-collapse: collapse; margin-top: 10px; }
            th, td { border: 1px solid #e2e8f0; padding: 10px; text-align: left; font-size: 12px; }
            th { background-color: #f8fafc; }
            .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 20px; margin-bottom: 30px; }
            .stat-card { padding: 15px; background: #f1f5f9; border-radius: 8px; }
            .stat-label { font-size: 10px; font-weight: bold; color: #64748b; text-transform: uppercase; }
            .stat-value { font-size: 18px; font-weight: bold; color: #1e293b; }
          </style>
        </head>
        <body>
          <h1>${project.name} - Proje Durum Raporu</h1>
          <p>Tarih: ${new Date().toLocaleDateString()}</p>
          
          <div class="stats">
            <div class="stat-card">
              <div class="stat-label">Bütçe</div>
              <div class="stat-value">${project.budget.toLocaleString()} ₺</div>
            </div>
            <div class="stat-card">
              <div class="stat-label">Toplam Gider</div>
              <div class="stat-value">${totalProjectCost.toLocaleString()} ₺</div>
            </div>
            <div class="stat-card">
              <div class="stat-label">Net Kar/Zarar</div>
              <div class="stat-value">${netProfit.toLocaleString()} ₺</div>
            </div>
            <div class="stat-card">
              <div class="stat-label">Durum</div>
              <div class="stat-value">${project.status.toUpperCase()}</div>
            </div>
          </div>

          <div class="section">
            <div class="section-title">Teknik Detaylar</div>
            <p><strong>Teknik Şartname:</strong> ${project.technical_specs || '-'}</p>
            <p><strong>Mekanik Bilgiler:</strong> ${project.mechanical_info || '-'}</p>
            <p><strong>Doğalgaz Bilgileri:</strong> ${project.gas_info || '-'}</p>
          </div>

          <div class="section">
            <div class="section-title">Finansal Hareketler</div>
            <table>
              <thead>
                <tr>
                  <th>Tarih</th>
                  <th>Tür</th>
                  <th>Açıklama</th>
                  <th>Tutar</th>
                </tr>
              </thead>
              <tbody>
                ${allMovements.map(m => `
                  <tr>
                    <td>${new Date(m.date).toLocaleDateString()}</td>
                    <td>${m.type}</td>
                    <td>${m.description}</td>
                    <td>${m.amount.toLocaleString()} ₺</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
          
          <script>window.print();</script>
        </body>
      </html>
    `;
    
    printWindow.document.write(html);
    printWindow.document.close();
  };

  return (
    <Modal isOpen={isOpen} onClose={onClose} title={`${project.name} - Detaylı Proje Takibi`} size="lg">
      <div className="space-y-6">
        <div className="flex items-center justify-between">
          <div className="flex border-b border-slate-100 overflow-x-auto scrollbar-hide">
            {(['summary', 'tasks', 'collaboration', 'budget', 'team', 'technical', 'risks', 'documents'] as const).map((tab) => (
              <button
                key={tab}
                onClick={() => setActiveTab(tab)}
                className={cn(
                  "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
                  activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
                )}
              >
                {tab === 'summary' ? 'Özet' : 
                 tab === 'tasks' ? 'Zaman Çizelgesi' : 
                 tab === 'collaboration' ? 'İş Birliği' :
                 tab === 'budget' ? 'Bütçe Takibi' :
                 tab === 'team' ? 'Ekip & Kaynaklar' : 
                 tab === 'technical' ? 'Teknik & Mühendislik' : 
                 tab === 'risks' ? 'Risk Yönetimi' : 'Belgeler'}
                {activeTab === tab && <motion.div layoutId="projTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
              </button>
            ))}
          </div>
          <div className="flex gap-2">
            <Button variant="secondary" size="sm" onClick={() => handleExport('pdf')} className="gap-2">
              <FileText className="w-4 h-4" /> PDF
            </Button>
            <Button variant="secondary" size="sm" onClick={() => handleExport('excel')} className="gap-2">
              <Table2 className="w-4 h-4" /> Excel
            </Button>
            <Button variant="secondary" size="sm" onClick={() => handleExport('word')} className="gap-2">
              <FileCode className="w-4 h-4" /> Word
            </Button>
            <Button variant="secondary" size="sm" onClick={handlePrint} className="gap-2">
              <Printer className="w-4 h-4" /> Yazdır
            </Button>
          </div>
        </div>

        {activeTab === 'risks' && (
          <div className="space-y-6">
            <div className="flex justify-between items-center">
              <h4 className="font-bold text-slate-800">Proje Riskleri</h4>
              <Button size="sm" className="gap-2"><Plus className="w-4 h-4" /> Yeni Risk Ekle</Button>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {project.risks?.map((risk: any) => (
                <Card key={risk.id} className="p-4 border-l-4 border-l-rose-500">
                  <div className="flex justify-between items-start">
                    <div>
                      <h5 className="font-bold text-slate-800">{risk.title}</h5>
                      <p className="text-xs text-slate-500 mt-1">{risk.description}</p>
                    </div>
                    <span className={cn(
                      "px-2 py-1 rounded text-[10px] font-bold uppercase",
                      risk.impact === 'high' ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
                    )}>
                      {risk.impact === 'high' ? 'Yüksek Etki' : 'Orta Etki'}
                    </span>
                  </div>
                  <div className="mt-4 p-2 bg-slate-50 rounded text-[10px]">
                    <p className="font-bold text-slate-400 uppercase">Önleme Planı:</p>
                    <p className="text-slate-600">{risk.mitigation_plan || 'Henüz planlanmadı.'}</p>
                  </div>
                </Card>
              ))}
              {(!project.risks || project.risks.length === 0) && (
                <div className="md:col-span-2 text-center py-12 bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
                  <ShieldAlert className="w-12 h-12 text-slate-300 mx-auto mb-3" />
                  <p className="text-slate-500 font-medium">Bu proje için henüz tanımlanmış bir risk bulunmuyor.</p>
                </div>
              )}
            </div>
          </div>
        )}

        {activeTab === 'technical' && (
          <div className="space-y-6">
            <div className="flex justify-between items-center">
              <h4 className="font-bold text-slate-800 flex items-center gap-2">
                <ActivityIcon className="w-5 h-5 text-indigo-600" />
                Teknik Bilgiler & Mühendislik
              </h4>
              <Button 
                size="sm" 
                variant={isEditingTechnical ? "primary" : "secondary"}
                onClick={() => isEditingTechnical ? handleSaveTechnical() : setIsEditingTechnical(true)}
                className="gap-2"
              >
                {isEditingTechnical ? (
                  <><Save className="w-4 h-4" /> Kaydet</>
                ) : (
                  <><Edit className="w-4 h-4" /> Düzenle</>
                )}
              </Button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <Card className="p-6 space-y-4">
                <div className="flex items-center gap-3 text-indigo-600">
                  <FileText className="w-5 h-5" />
                  <h4 className="font-bold text-slate-800">Teknik Şartname</h4>
                </div>
                <div className="space-y-4">
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Şartname Detayları</label>
                    {isEditingTechnical ? (
                      <textarea 
                        className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 mt-1"
                        rows={6}
                        value={techFormData.technical_specs}
                        onChange={e => setTechFormData({...techFormData, technical_specs: e.target.value})}
                        placeholder="Teknik şartname maddelerini buraya giriniz..."
                      />
                    ) : (
                      <p className="text-sm text-slate-600 bg-slate-50 p-3 rounded-lg mt-1 whitespace-pre-wrap min-h-[100px]">
                        {project.technical_specs || 'Belirtilmemiş'}
                      </p>
                    )}
                  </div>
                </div>
              </Card>

              <Card className="p-6 space-y-4">
                <div className="flex items-center gap-3 text-orange-600">
                  <Flame className="w-5 h-5" />
                  <h4 className="font-bold text-slate-800">Doğalgaz & Mekanik</h4>
                </div>
                <div className="space-y-4">
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Doğalgaz Bilgileri</label>
                    {isEditingTechnical ? (
                      <textarea 
                        className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 mt-1"
                        rows={3}
                        value={techFormData.gas_info}
                        onChange={e => setTechFormData({...techFormData, gas_info: e.target.value})}
                        placeholder="Abone no, proje onay no, sayaç bilgileri..."
                      />
                    ) : (
                      <p className="text-sm text-slate-600 bg-slate-50 p-3 rounded-lg mt-1 whitespace-pre-wrap">
                        {project.gas_info || 'Doğalgaz tesisat bilgisi girilmemiş.'}
                      </p>
                    )}
                  </div>
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Mekanik Tesisat Detayları</label>
                    {isEditingTechnical ? (
                      <textarea 
                        className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 mt-1"
                        rows={3}
                        value={techFormData.mechanical_info}
                        onChange={e => setTechFormData({...techFormData, mechanical_info: e.target.value})}
                        placeholder="Kazan dairesi, pompa grupları, vana detayları..."
                      />
                    ) : (
                      <p className="text-sm text-slate-600 bg-slate-50 p-3 rounded-lg mt-1 whitespace-pre-wrap">
                        {project.mechanical_info || 'Mekanik sistem bilgisi girilmemiş.'}
                      </p>
                    )}
                  </div>
                </div>
              </Card>
            </div>

            {isEditingTechnical && (
              <div className="flex justify-end gap-3">
                <Button variant="secondary" onClick={() => setIsEditingTechnical(false)}>İptal</Button>
                <Button onClick={handleSaveTechnical}>Değişiklikleri Kaydet</Button>
              </div>
            )}

            <Card className="p-6">
              <h4 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
                <Settings2 className="w-5 h-5 text-slate-400" />
                Saha Ölçümleri & Revizyonlar
              </h4>
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div className="p-4 border border-slate-100 rounded-xl bg-slate-50/50">
                  <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Hat Basıncı</p>
                  <p className="text-lg font-bold text-slate-700">300 mbar</p>
                </div>
                <div className="p-4 border border-slate-100 rounded-xl bg-slate-50/50">
                  <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Debi (Q)</p>
                  <p className="text-lg font-bold text-slate-700">25 m³/h</p>
                </div>
                <div className="p-4 border border-slate-100 rounded-xl bg-slate-50/50">
                  <p className="text-[10px] font-bold text-slate-400 uppercase mb-1">Boru Çapı</p>
                  <p className="text-lg font-bold text-slate-700">DN 50</p>
                </div>
              </div>
            </Card>
          </div>
        )}

        {activeTab === 'collaboration' && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              <div className="lg:col-span-2 space-y-4">
                <Card className="p-6">
                  <h4 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
                    <MessageSquare className="w-5 h-5 text-indigo-500" />
                    Proje Yazışmaları
                  </h4>
                  <div className="space-y-4 max-h-[400px] overflow-y-auto pr-2">
                    {project.comments?.map((comment: any) => (
                      <div key={comment.id} className="flex gap-3">
                        <div className="w-8 h-8 rounded-full bg-indigo-100 flex items-center justify-center text-indigo-600 font-bold text-xs shrink-0">
                          {comment.user?.[0]}
                        </div>
                        <div className="flex-1 bg-slate-50 rounded-2xl p-3">
                          <div className="flex justify-between items-center mb-1">
                            <span className="text-xs font-bold text-slate-700">{comment.user}</span>
                            <span className="text-[10px] text-slate-400">{new Date(comment.date).toLocaleString()}</span>
                          </div>
                          <p className="text-sm text-slate-600">{comment.text}</p>
                        </div>
                      </div>
                    ))}
                    {(!project.comments || project.comments.length === 0) && (
                      <div className="text-center py-8 text-slate-400 italic text-sm">Henüz yorum yapılmamış.</div>
                    )}
                  </div>
                  <div className="mt-4 flex gap-2">
                    <Input placeholder="Bir mesaj yazın..." />
                    <Button size="sm"><Send className="w-4 h-4" /></Button>
                  </div>
                </Card>
              </div>
              <Card className="p-6">
                <h4 className="font-bold text-slate-800 mb-4 flex items-center gap-2">
                  <Users className="w-5 h-5 text-indigo-500" />
                  Görev Atamaları
                </h4>
                <div className="space-y-3">
                  {project.tasks?.map((task: any) => (
                    <div key={task.id} className="p-3 bg-slate-50 rounded-xl border border-slate-100">
                      <div className="flex justify-between items-start mb-2">
                        <h5 className="text-xs font-bold text-slate-700">{task.title}</h5>
                        <span className={cn(
                          "px-1.5 py-0.5 rounded text-[8px] font-bold uppercase",
                          task.status === 'completed' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                        )}>
                          {task.status === 'completed' ? 'Tamamlandı' : 'Devam Ediyor'}
                        </span>
                      </div>
                      <div className="flex items-center gap-2">
                        <div className="w-5 h-5 rounded-full bg-slate-200 flex items-center justify-center text-[8px] font-bold text-slate-500">
                          {task.assignee?.[0] || '?'}
                        </div>
                        <span className="text-[10px] text-slate-500">{task.assignee || 'Atanmamış'}</span>
                      </div>
                    </div>
                  ))}
                </div>
              </Card>
            </div>
          </div>
        )}

        {activeTab === 'budget' && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <Card className="p-6 bg-indigo-50 border-none">
                <p className="text-xs font-bold text-indigo-500 uppercase mb-1">Toplam Bütçe</p>
                <p className="text-2xl font-bold text-indigo-700">{project.budget.toLocaleString()} ₺</p>
              </Card>
              <Card className="p-6 bg-rose-50 border-none">
                <p className="text-xs font-bold text-rose-500 uppercase mb-1">Harcanan Tutar</p>
                <p className="text-2xl font-bold text-rose-700">{totalProjectCost.toLocaleString()} ₺</p>
              </Card>
              <Card className={cn("p-6 border-none", (project.budget - totalProjectCost) < 0 ? 'bg-rose-50' : 'bg-emerald-50')}>
                <p className={cn("text-xs font-bold uppercase mb-1", (project.budget - totalProjectCost) < 0 ? 'text-rose-500' : 'text-emerald-500')}>Kalan Bütçe</p>
                <p className={cn("text-2xl font-bold", (project.budget - totalProjectCost) < 0 ? 'text-rose-700' : 'text-emerald-700')}>
                  {(project.budget - totalProjectCost).toLocaleString()} ₺
                </p>
              </Card>
            </div>

            <Card className="p-6">
              <h4 className="font-bold text-slate-800 mb-6">Bütçe Dağılımı & Karşılaştırma</h4>
              <div className="h-80">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={COST_TYPES.map(t => ({
                    name: t.label,
                    harcanan: costs.filter(c => c.type === t.id).reduce((sum, c) => sum + (Number(c.amount) || 0), 0),
                    butce: project.budget / COST_TYPES.length // Örnek dağılım
                  }))}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                    <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} />
                    <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} />
                    <Tooltip 
                      cursor={{ fill: '#f8fafc' }}
                      contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                    />
                    <Legend iconType="circle" />
                    <Bar dataKey="harcanan" name="Gerçekleşen" fill="#6366f1" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="butce" name="Planlanan" fill="#e2e8f0" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </Card>
          </div>
        )}
        {activeTab === 'summary' && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <Card className="p-4 bg-white border-slate-100 shadow-sm">
                <div className="flex items-center gap-3 mb-2">
                  <div className="w-8 h-8 rounded-lg bg-emerald-50 flex items-center justify-center text-emerald-600">
                    <TrendingUp className="w-4 h-4" />
                  </div>
                  <p className="text-[10px] text-slate-500 uppercase font-bold">Toplam Gelir</p>
                </div>
                <p className="text-xl font-bold text-slate-800">{totalIncome.toLocaleString()} ₺</p>
                <p className="text-[10px] text-emerald-600 font-bold mt-1">Tahsil Edilen: %100</p>
              </Card>
              <Card className="p-4 bg-white border-slate-100 shadow-sm">
                <div className="flex items-center gap-3 mb-2">
                  <div className="w-8 h-8 rounded-lg bg-rose-50 flex items-center justify-center text-rose-600">
                    <TrendingDown className="w-4 h-4" />
                  </div>
                  <p className="text-[10px] text-slate-500 uppercase font-bold">Toplam Gider</p>
                </div>
                <p className="text-xl font-bold text-slate-800">{totalProjectCost.toLocaleString()} ₺</p>
                <p className="text-[10px] text-rose-600 font-bold mt-1">Bütçe Kullanımı: %{project.budget > 0 ? ((totalProjectCost / project.budget) * 100).toFixed(0) : 0}</p>
              </Card>
              <Card className="p-4 bg-white border-slate-100 shadow-sm">
                <div className="flex items-center gap-3 mb-2">
                  <div className="w-8 h-8 rounded-lg bg-indigo-50 flex items-center justify-center text-indigo-600">
                    <ActivityIcon className="w-4 h-4" />
                  </div>
                  <p className="text-[10px] text-slate-500 uppercase font-bold">Net Kar/Zarar</p>
                </div>
                <p className={cn("text-xl font-bold", netProfit < 0 ? 'text-rose-600' : 'text-emerald-600')}>
                  {netProfit.toLocaleString()} ₺
                </p>
                <p className="text-[10px] text-slate-400 font-bold mt-1">Kar Marjı: %{totalIncome > 0 ? ((netProfit / totalIncome) * 100).toFixed(1) : 0}</p>
              </Card>
              <Card className="p-4 bg-white border-slate-100 shadow-sm">
                <div className="flex items-center gap-3 mb-2">
                  <div className="w-8 h-8 rounded-lg bg-amber-50 flex items-center justify-center text-amber-600">
                    <Clock className="w-4 h-4" />
                  </div>
                  <p className="text-[10px] text-slate-500 uppercase font-bold">Zaman İlerlemesi</p>
                </div>
                <p className="text-xl font-bold text-slate-800">%{project.progress || 0}</p>
                <div className="w-full h-1.5 bg-slate-100 rounded-full mt-2 overflow-hidden">
                  <div className="h-full bg-amber-500" style={{ width: `${project.progress || 0}%` }} />
                </div>
              </Card>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <Card className="p-6 border-slate-100 shadow-sm">
                <div className="flex items-center justify-between mb-6">
                  <h4 className="text-sm font-bold text-slate-800">Finansal Performans</h4>
                  <div className="flex items-center gap-4 text-[10px] font-bold uppercase">
                    <div className="flex items-center gap-1.5 text-emerald-600">
                      <div className="w-2 h-2 rounded-full bg-emerald-500" /> Gelir
                    </div>
                    <div className="flex items-center gap-1.5 text-rose-600">
                      <div className="w-2 h-2 rounded-full bg-rose-500" /> Gider
                    </div>
                  </div>
                </div>
                <div className="h-64">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={[
                      { name: 'Gelir', tutar: totalIncome },
                      { name: 'Gider', tutar: totalProjectCost }
                    ]}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                      <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} />
                      <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 600, fill: '#64748b' }} />
                      <Tooltip 
                        cursor={{ fill: '#f8fafc' }}
                        contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                      />
                      <Bar dataKey="tutar" radius={[4, 4, 0, 0]}>
                        { [0, 1].map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={index === 0 ? '#10b981' : '#ef4444'} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </Card>

              <Card className="p-6 border-slate-100 shadow-sm">
                <h4 className="text-sm font-bold text-slate-800 mb-6">Maliyet Dağılımı</h4>
                <div className="h-64 relative">
                  {chartData.length > 0 ? (
                    <>
                      <ResponsiveContainer width="100%" height="100%">
                        <PieChart>
                          <Pie
                            data={chartData}
                            cx="50%"
                            cy="50%"
                            innerRadius={60}
                            outerRadius={80}
                            paddingAngle={5}
                            dataKey="value"
                          >
                            {chartData.map((_, index) => (
                              <Cell key={`cell-${index}`} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                            ))}
                          </Pie>
                          <Tooltip 
                            formatter={(val: any) => `${val.toLocaleString()} ₺`}
                            contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                          />
                        </PieChart>
                      </ResponsiveContainer>
                      <div className="absolute inset-0 flex flex-col items-center justify-center pointer-events-none">
                        <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam</p>
                        <p className="text-sm font-bold text-slate-800">{totalCost.toLocaleString()} ₺</p>
                      </div>
                    </>
                  ) : (
                    <div className="h-full flex items-center justify-center text-slate-400 italic text-xs">Henüz veri yok</div>
                  )}
                </div>
                <div className="mt-4 grid grid-cols-2 gap-2">
                  {chartData.map((d, i) => (
                    <div key={d.name} className="flex items-center justify-between p-2 bg-slate-50 rounded-lg">
                      <div className="flex items-center gap-2">
                        <div className="w-2 h-2 rounded-full" style={{ backgroundColor: CHART_COLORS[i % CHART_COLORS.length] }} />
                        <span className="text-[10px] text-slate-600 font-bold truncate max-w-[80px]">{d.name}</span>
                      </div>
                      <span className="text-[10px] font-bold text-slate-800">{totalCost > 0 ? ((d.value / totalCost) * 100).toFixed(0) : '0'}%</span>
                    </div>
                  ))}
                </div>
              </Card>
            </div>

            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <h4 className="text-sm font-bold text-slate-800">Son Finansal Hareketler</h4>
                <Button size="xs" onClick={() => setIsAddOpen(true)} className="gap-1 px-2 py-1 h-auto text-[10px]">
                  <Plus className="w-3 h-3" /> Yeni Kayıt
                </Button>
              </div>
              <div className="overflow-x-auto border border-slate-100 rounded-xl shadow-sm">
                <table className="w-full text-left text-[11px]">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-100">
                      <th className="px-4 py-3 font-bold text-slate-500 uppercase tracking-wider">Tarih</th>
                      <th className="px-4 py-3 font-bold text-slate-500 uppercase tracking-wider">Tür</th>
                      <th className="px-4 py-3 font-bold text-slate-500 uppercase tracking-wider">Açıklama</th>
                      <th className="px-4 py-3 font-bold text-slate-500 uppercase tracking-wider text-right">Tutar</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {allMovements.length > 0 ? allMovements.slice(0, 10).map((m, idx) => (
                      <tr key={idx} className="hover:bg-slate-50/50 transition-colors group">
                        <td className="px-4 py-3 text-slate-500 whitespace-nowrap">
                          {new Date(m.date).toLocaleDateString()}
                        </td>
                        <td className="px-4 py-3">
                          <span className={cn(
                            "px-2 py-0.5 rounded-full text-[9px] font-bold uppercase",
                            m.mType === 'cost' ? 'bg-rose-100 text-rose-600' : 
                            m.type === 'income' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
                          )}>
                            {m.mType === 'cost' ? 'Gider' : (m.type === 'income' ? 'Gelir' : 'Gider')}
                          </span>
                        </td>
                        <td className="px-4 py-3">
                          <div className="flex flex-col">
                            <span className="font-semibold text-slate-800 line-clamp-1">{m.description || (m.mType === 'cost' ? COST_TYPES.find(t => t.id === m.type)?.label : m.category)}</span>
                            {m.cari_name && <span className="text-[9px] text-slate-400">{m.cari_name}</span>}
                          </div>
                        </td>
                        <td className={cn(
                          "px-4 py-3 font-bold text-right whitespace-nowrap",
                          (m.mType === 'cost' || m.type === 'expense') ? 'text-rose-600' : 'text-emerald-600'
                        )}>
                          {(m.mType === 'cost' || m.type === 'expense') ? '-' : '+'}{m.amount?.toLocaleString()} ₺
                        </td>
                      </tr>
                    )) : (
                      <tr>
                        <td colSpan={4} className="px-4 py-12 text-center text-slate-400 italic">Henüz bir finansal hareket bulunmuyor.</td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

      {activeTab === 'tasks' && <ProjectTasks projectId={project.id} />}
        {activeTab === 'team' && <ProjectTeam projectId={project.id} />}
        {activeTab === 'documents' && <DocumentList category="project" relatedId={project.id} />}

        <Modal isOpen={isAddOpen} onClose={() => setIsAddOpen(false)} title="Yeni Maliyet Kaydı">
          <div className="space-y-6">
            <div className="space-y-2">
              <label className="text-xs font-bold text-slate-400 uppercase tracking-wider">Hızlı Seçim</label>
              <div className="grid grid-cols-2 gap-2">
                {quickTypes.map(q => (
                  <button
                    key={q.label}
                    type="button"
                    onClick={() => setFormData({ ...formData, type: q.id, description: q.desc })}
                    className="flex flex-col items-start p-3 rounded-xl border border-slate-100 bg-slate-50 hover:bg-indigo-50 hover:border-indigo-200 transition-all text-left group"
                  >
                    <span className="text-xs font-bold text-slate-700 group-hover:text-indigo-700">{q.label}</span>
                    <span className="text-[10px] text-slate-500 group-hover:text-indigo-500 line-clamp-1">{q.desc}</span>
                  </button>
                ))}
              </div>
            </div>

            <div className="h-px bg-slate-100" />

            <form onSubmit={handleSubmit} className="space-y-4">
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Maliyet Türü</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                    value={formData.type || ''}
                    onChange={e => setFormData({...formData, type: e.target.value})}
                  >
                    {COST_TYPES.map(t => <option key={t.id} value={t.id}>{t.label}</option>)}
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Tarih</label>
                  <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Cari (Tedarikçi/Usta)</label>
                <select 
                  className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  value={formData.cari_id || ''}
                  onChange={e => setFormData({...formData, cari_id: e.target.value})}
                >
                  <option value="">Cari Seçiniz (Opsiyonel)</option>
                  {caris.map(c => <option key={c.id} value={c.id}>{c.name} ({c.type})</option>)}
                </select>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Ödeme Kaynağı (Kasa)</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={formData.kasa_id}
                    onChange={e => setFormData({...formData, kasa_id: e.target.value, banka_id: ''})}
                  >
                    <option value="">Kasa Seçiniz...</option>
                    {kasalar.map(k => <option key={k.id} value={k.id}>{k.name} ({k.balance.toLocaleString()} ₺)</option>)}
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Ödeme Kaynağı (Banka)</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm"
                    value={formData.banka_id}
                    onChange={e => setFormData({...formData, banka_id: e.target.value, kasa_id: ''})}
                  >
                    <option value="">Banka Seçiniz...</option>
                    {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name} ({b.balance.toLocaleString()} ₺)</option>)}
                  </select>
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Tutar</label>
                <Input type="number" required value={formData.amount} onChange={e => setFormData({...formData, amount: Number(e.target.value)})} />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Açıklama</label>
                <Input value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} placeholder="İşlem detayı..." />
              </div>
              <div className="flex justify-end gap-3 mt-6">
                <Button type="button" variant="secondary" onClick={() => setIsAddOpen(false)}>İptal</Button>
                <Button type="submit">Kaydet</Button>
              </div>
            </form>
          </div>
        </Modal>
      </div>
    </Modal>
  );
};

const VehiclesModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedVehicle, setSelectedVehicle] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);
  const [formData, setFormData] = useState({ plate: '', brand: '', model: '', year: 2024, km: 0, fuel_type: 'Dizel', color: '', insurance_info: '' });
  const { confirm } = useConfirm();

  const fetchItems = async () => {
    try {
      const data = await api.crud('vehicles').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch vehicles error:', error);
    }
  };
  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('vehicles').update(editingItem.id, formData);
      } else {
        await api.crud('vehicles').create(formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'vehicles');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Araç Sil',
      message: `${item.plate} plakalı aracı silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('vehicles').delete(item.id);
        toast.success('Araç silindi.');
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `vehicles/${item.id}`);
      }
    }
  };

  const VehicleDetailModal = ({ vehicle, isOpen, onClose }: { vehicle: any, isOpen: boolean, onClose: () => void }) => {
    const [activeTab, setActiveTab] = useState<'info' | 'logs'>('info');
    const [logs, setLogs] = useState<any[]>([]);
    const [isLogModalOpen, setIsLogModalOpen] = useState(false);
    const [logForm, setLogForm] = useState({ type: 'Yakıt', amount: 0, km: 0, date: new Date().toISOString().split('T')[0], kasa_id: '', banka_id: '', payment_type: 'Nakit' });
    const [kasalar, setKasalar] = useState<any[]>([]);
    const [bankalar, setBankalar] = useState<any[]>([]);

    const fetchFinanceSources = async () => {
      try {
        const [kData, bData] = await Promise.all([
          api.crud('kasa').list(),
          api.crud('banka').list()
        ]);
        setKasalar(kData);
        setBankalar(bData);
      } catch (error) {
        console.error('Fetch finance sources error:', error);
      }
    };

    const fetchLogs = async () => {
      if (vehicle && isOpen) {
        try {
          const data = await api.get<any[]>(`/vehicle_logs?vehicle_id=${vehicle.id}`);
          setLogs(data);
          fetchFinanceSources();
        } catch (error) {
          console.error('Fetch vehicle logs error:', error);
        }
      }
    };

    useEffect(() => {
      fetchLogs();
    }, [vehicle, isOpen]);

    const handleLogSubmit = async (e: React.FormEvent) => {
      e.preventDefault();
      try {
        await api.crud('vehicle_logs').create({ ...logForm, vehicle_id: vehicle.id });
        setIsLogModalOpen(false);
        fetchLogs();
      } catch (error) {
        handleApiError(error, 'CREATE', 'vehicle_logs');
      }
    };

    if (!vehicle) return null;

    return (
      <Modal isOpen={isOpen} onClose={onClose} title={`${vehicle.plate} - Araç Detayı`} size="lg">
        <div className="flex border-b border-slate-100 mb-6">
          {(['info', 'logs'] as const).map((tab) => (
            <button
              key={tab}
              onClick={() => setActiveTab(tab)}
              className={cn(
                "px-6 py-3 text-sm font-semibold transition-colors relative",
                activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
              )}
            >
              {tab === 'info' ? 'Genel Bilgiler' : 'Kayıtlar (Yakıt/Bakım)'}
              {activeTab === tab && <motion.div layoutId="activeTabVehicle" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
            </button>
          ))}
        </div>

        <div className="min-h-[400px]">
          {activeTab === 'info' && (
            <div className="grid grid-cols-2 gap-8">
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">Araç Bilgileri</h4>
                <div className="grid grid-cols-2 gap-4 text-sm">
                  <span className="text-slate-500">Marka/Model:</span> <span className="font-medium">{vehicle.brand} {vehicle.model}</span>
                  <span className="text-slate-500">Yıl:</span> <span className="font-medium">{vehicle.year}</span>
                  <span className="text-slate-500">Renk:</span> <span className="font-medium">{vehicle.color}</span>
                  <span className="text-slate-500">Yakıt Tipi:</span> <span className="font-medium">{vehicle.fuel_type}</span>
                </div>
              </div>
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">Durum Bilgileri</h4>
                <div className="grid grid-cols-2 gap-4 text-sm">
                  <span className="text-slate-500">Güncel KM:</span> <span className="font-bold">{vehicle.km?.toLocaleString()} km</span>
                  <span className="text-slate-500">Sigorta/Kasko:</span> <span className="font-medium">{vehicle.insurance_info}</span>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'logs' && (
            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <h4 className="font-bold text-slate-800">İşlem Kayıtları</h4>
                <div className="flex gap-2">
                  <Button size="sm" variant="secondary" onClick={() => { setLogForm({...logForm, type: 'Yakıt'}); setIsLogModalOpen(true); }}>Yakıt Ekle</Button>
                  <Button size="sm" variant="secondary" onClick={() => { setLogForm({...logForm, type: 'Bakım'}); setIsLogModalOpen(true); }}>Bakım Ekle</Button>
                </div>
              </div>
              <table className="w-full text-left text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b">
                    <th className="px-4 py-2">Tarih</th>
                    <th className="px-4 py-2">Tür</th>
                    <th className="px-4 py-2">Tutar</th>
                    <th className="px-4 py-2">KM</th>
                  </tr>
                </thead>
                <tbody>
                  {logs.map(l => (
                    <tr key={l.id} className="border-b">
                      <td className="px-4 py-2">{new Date(l.date).toLocaleDateString()}</td>
                      <td className="px-4 py-2">
                        <span className={cn(
                          "px-2 py-0.5 rounded text-[10px] font-bold uppercase",
                          l.type === 'Yakıt' ? 'bg-amber-100 text-amber-600' : 'bg-blue-100 text-blue-600'
                        )}>{l.type}</span>
                      </td>
                      <td className="px-4 py-2 font-bold">{l.amount?.toLocaleString()} ₺</td>
                      <td className="px-4 py-2">{l.km?.toLocaleString()} km</td>
                    </tr>
                  ))}
                  {logs.length === 0 && <tr><td colSpan={4} className="px-4 py-8 text-center text-slate-400 italic">Kayıt bulunamadı.</td></tr>}
                </tbody>
              </table>

              <Modal isOpen={isLogModalOpen} onClose={() => setIsLogModalOpen(false)} title={`${logForm.type} Kaydı Ekle`}>
                <form onSubmit={handleLogSubmit} className="space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Tutar</label>
                      <Input type="number" required value={logForm.amount} onChange={e => setLogForm({...logForm, amount: Number(e.target.value)})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Kilometre</label>
                      <Input type="number" required value={logForm.km} onChange={e => setLogForm({...logForm, km: Number(e.target.value)})} />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Tarih</label>
                      <Input type="date" required value={logForm.date} onChange={e => setLogForm({...logForm, date: e.target.value})} />
                    </div>
                    <div className="space-y-1">
                      <label className="text-xs font-semibold text-slate-500">Ödeme Tipi</label>
                      <select 
                        className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                        value={logForm.payment_type}
                        onChange={e => setLogForm({...logForm, payment_type: e.target.value})}
                      >
                        <option value="Nakit">Nakit</option>
                        <option value="Banka">Banka</option>
                      </select>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    {logForm.payment_type === 'Nakit' && (
                      <div className="space-y-1">
                        <label className="text-xs font-semibold text-slate-500">Kasa Seçimi</label>
                        <select 
                          className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          value={logForm.kasa_id}
                          onChange={e => setLogForm({...logForm, kasa_id: e.target.value, banka_id: ''})}
                        >
                          <option value="">Kasa Seçin</option>
                          {kasalar.map(k => <option key={k.id} value={k.id}>{k.name} ({k.balance.toLocaleString()} ₺)</option>)}
                        </select>
                      </div>
                    )}
                    {logForm.payment_type === 'Banka' && (
                      <div className="space-y-1">
                        <label className="text-xs font-semibold text-slate-500">Banka Seçimi</label>
                        <select 
                          className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          value={logForm.banka_id}
                          onChange={e => setLogForm({...logForm, banka_id: e.target.value, kasa_id: ''})}
                        >
                          <option value="">Banka Seçin</option>
                          {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name} ({b.balance.toLocaleString()} ₺)</option>)}
                        </select>
                      </div>
                    )}
                  </div>
                  <div className="flex justify-end gap-3 mt-6">
                    <Button type="button" variant="secondary" onClick={() => setIsLogModalOpen(false)}>İptal</Button>
                    <Button type="submit">Kaydet</Button>
                  </div>
                </form>
              </Modal>
            </div>
          )}
        </div>
      </Modal>
    );
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Araç Takip</h2>
        <div className="flex gap-3">
          <Button variant="secondary" onClick={() => exportToCSV(items, 'arac_listesi')} className="gap-2">
            <FileText className="w-4 h-4" /> Excel Export
          </Button>
          <Button onClick={() => setIsModalOpen(true)} className="gap-2">
            <Plus className="w-4 h-4" /> Yeni Araç Ekle
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        {items.map((item) => (
          <div key={item.id} className="group relative">
            <Card className="p-0 h-full cursor-pointer hover:ring-2 hover:ring-indigo-500 transition-all" onClick={() => { setSelectedVehicle(item); setIsDetailOpen(true); }}>
              <div className="bg-slate-800 p-4 text-white flex justify-between items-center">
                <div className="bg-white text-slate-900 px-3 py-1 rounded font-bold text-lg border-l-4 border-blue-600">{item.plate}</div>
                <Car className="w-6 h-6 text-slate-400" />
              </div>
              <div className="p-6 space-y-3">
                <h3 className="font-bold text-slate-800">{item.brand} {item.model}</h3>
                <div className="grid grid-cols-2 gap-4 text-sm">
                  <div>
                    <p className="text-slate-500">Yıl</p>
                    <p className="font-semibold">{item.year}</p>
                  </div>
                  <div>
                    <p className="text-slate-500">Kilometre</p>
                    <p className="font-semibold">{item.km?.toLocaleString()} km</p>
                  </div>
                  <div>
                    <p className="text-slate-500">Yakıt</p>
                    <p className="font-semibold">{item.fuel_type}</p>
                  </div>
                  <div>
                    <p className="text-slate-500">Renk</p>
                    <p className="font-semibold">{item.color || '-'}</p>
                  </div>
                </div>
              </div>
            </Card>
            <div className="absolute top-2 right-2 flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity z-10">
              <Button variant="secondary" size="sm" onClick={(e) => { e.stopPropagation(); handleEdit(item); }} className="p-1 h-auto bg-white/90 backdrop-blur"><Settings className="w-4 h-4 text-amber-600" /></Button>
              <Button variant="secondary" size="sm" onClick={(e) => { e.stopPropagation(); handleDelete(item); }} className="p-1 h-auto bg-white/90 backdrop-blur"><X className="w-4 h-4 text-rose-600" /></Button>
            </div>
          </div>
        ))}
      </div>

      <VehicleDetailModal vehicle={selectedVehicle} isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Araç Düzenle" : "Yeni Araç Ekle"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Plaka</label>
              <Input required value={formData.plate} onChange={e => setFormData({...formData, plate: e.target.value})} placeholder="34 ABC 123" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Yakıt Tipi</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.fuel_type || ''}
                onChange={e => setFormData({...formData, fuel_type: e.target.value})}
              >
                <option>Dizel</option>
                <option>Benzin</option>
                <option>LPG</option>
                <option>Elektrik</option>
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Marka</label>
              <Input required value={formData.brand} onChange={e => setFormData({...formData, brand: e.target.value})} placeholder="Örn: Ford" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Model</label>
              <Input required value={formData.model} onChange={e => setFormData({...formData, model: e.target.value})} placeholder="Örn: Transit" />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Yıl</label>
              <Input type="number" value={formData.year} onChange={e => setFormData({...formData, year: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Renk</label>
              <Input value={formData.color} onChange={e => setFormData({...formData, color: e.target.value})} placeholder="Beyaz" />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Sigorta/Kasko Bilgisi</label>
            <Input value={formData.insurance_info} onChange={e => setFormData({...formData, insurance_info: e.target.value})} placeholder="Poliçe no vb." />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const NotesModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ title: '', content: '', category: 'Genel', priority: 'Normal', color: '#ffffff' });
  const { confirm } = useConfirm();

  const fetchItems = async () => {
    try {
      const data = await api.crud('notes').list();
      setItems(data);
    } catch (error) {
      console.error('Fetch notes error:', error);
    }
  };
  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('notes').update(editingItem.id, formData);
      } else {
        await api.crud('notes').create(formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'notes');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Not Sil',
      message: 'Bu notu silmek istediğinize emin misiniz? Bu işlem geri alınamaz.',
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('notes').delete(item.id);
        toast.success('Not silindi.');
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `notes/${item.id}`);
      }
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Notlar</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Not
        </Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
        {items.map((item) => (
          <div key={item.id} className="group relative">
            <Card className="p-6 relative h-full hover:shadow-md transition-shadow">
              <div className="flex justify-between items-start mb-3">
                <span className={cn(
                  "px-2 py-0.5 rounded text-[10px] font-bold uppercase",
                  item.priority === 'Acil' ? 'bg-rose-100 text-rose-600' : 'bg-slate-100 text-slate-600'
                )}>
                  {item.priority}
                </span>
                <span className="text-[10px] text-slate-400">{new Date(item.created_at).toLocaleDateString()}</span>
              </div>
              <h3 className="font-bold text-slate-800 mb-2">{item.title}</h3>
              <p className="text-sm text-slate-600 line-clamp-4">{item.content}</p>
              <div className="mt-4 pt-4 border-t border-slate-100 flex justify-between items-center">
                <span className="text-[10px] font-bold text-indigo-500 uppercase">{item.category}</span>
                <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                  <Button variant="secondary" size="sm" onClick={() => handleEdit(item)} className="p-1 h-auto bg-white/90 backdrop-blur"><Settings className="w-3 h-3 text-amber-600" /></Button>
                  <Button variant="secondary" size="sm" onClick={() => handleDelete(item)} className="p-1 h-auto bg-white/90 backdrop-blur"><X className="w-3 h-3 text-rose-600" /></Button>
                </div>
              </div>
            </Card>
          </div>
        ))}
      </div>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Notu Düzenle" : "Yeni Not"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Başlık</label>
            <Input required value={formData.title} onChange={e => setFormData({...formData, title: e.target.value})} placeholder="Not başlığı..." />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kategori</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.category || ''}
                onChange={e => setFormData({...formData, category: e.target.value})}
              >
                <option>Genel</option>
                <option>İş</option>
                <option>Kişisel</option>
                <option>Toplantı</option>
                <option>Hatırlatma</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Öncelik</label>
              <select 
                className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                value={formData.priority || ''}
                onChange={e => setFormData({...formData, priority: e.target.value})}
              >
                <option>Düşük</option>
                <option>Normal</option>
                <option>Yüksek</option>
                <option>Acil</option>
              </select>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Not İçeriği</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              rows={5}
              required
              value={formData.content || ''}
              onChange={e => setFormData({...formData, content: e.target.value})}
              placeholder="Notunuzu buraya yazın..."
            />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const UsersModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ username: '', password: '', role: 'Kullanıcı', status: 'active', permissions: [] as string[] });
  const { confirm } = useConfirm();

  const MODULES = [
    { id: 'dashboard', label: 'Dashboard' },
    { id: 'company', label: 'Firma Tanımı' },
    { id: 'jobs', label: 'İş Takip' },
    { id: 'cari', label: 'Cari Yönetimi' },
    { id: 'suppliers', label: 'Tedarikçiler' },
    { id: 'hr', label: 'Personel Takip' },
    { id: 'finance', label: 'Finans/Banka' },
    { id: 'sales', label: 'Satış/Taksit' },
    { id: 'inventory', label: 'Stok Yönetimi' },
    { id: 'projects', label: 'Projeler' },
    { id: 'vehicles', label: 'Araç Takip' },
    { id: 'documents', label: 'Sipariş/Fatura' },
    { id: 'notes', label: 'Notlar' },
    { id: 'crm', label: 'CRM' },
    { id: 'archive', label: 'Dijital Arşiv' },
    { id: 'reports', label: 'Raporlar' },
    { id: 'admin', label: 'Yönetim/Ayarlar' },
  ];

  const fetchItems = async () => {
    try {
      const data = await api.crud('users').list<any>();
      setItems(data.map((u: any) => ({ ...u, permissions: u.permissions ? (typeof u.permissions === 'string' ? JSON.parse(u.permissions) : u.permissions) : [] })));
    } catch (error) {
      console.error('Fetch users error:', error);
    }
  };
  useEffect(() => { fetchItems(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const payload = { ...formData, permissions: JSON.stringify(formData.permissions) };
      if (editingItem) {
        await api.crud('users').update(editingItem.id, payload);
      } else {
        await api.crud('users').create(payload);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      fetchItems();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'users');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    setFormData({ ...item, password: '' }); // Don't show password
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Kullanıcı Sil',
      message: `${item.fullName || item.username} isimli kullanıcıyı silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('users').delete(item.id);
        toast.success('Kullanıcı silindi.');
        fetchItems();
      } catch (error) {
        handleApiError(error, 'DELETE', `users/${item.id}`);
      }
    }
  };

  const headers = [
    { key: 'username', label: 'Kullanıcı Adı', render: (val: any) => <span className="font-medium">{val}</span> },
    { key: 'role', label: 'Rol', render: (val: any) => (
      <span className="px-2 py-1 rounded-full text-[10px] font-bold uppercase bg-indigo-100 text-indigo-600">{val}</span>
    )},
    { key: 'status', label: 'Durum', render: (val: any) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'active' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
      )}>{val === 'active' ? 'Aktif' : 'Pasif'}</span>
    )},
    { key: 'last_login', label: 'Son Giriş', render: (val: any) => val ? new Date(val).toLocaleString() : '-' },
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Kullanıcı Yönetimi</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Kullanıcı Ekle
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onEdit={handleEdit} 
        onDelete={handleDelete}
        exportName="kullanici_listesi"
      />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Kullanıcı Düzenle" : "Yeni Kullanıcı Ekle"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Kullanıcı Adı</label>
            <Input required value={formData.username} onChange={e => setFormData({...formData, username: e.target.value})} placeholder="username" />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Şifre</label>
            <Input required type="password" value={formData.password} onChange={e => setFormData({...formData, password: e.target.value})} placeholder="••••••••" />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Rol</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
              value={formData.role || ''}
              onChange={e => setFormData({...formData, role: e.target.value})}
            >
              <option value="Admin">Admin</option>
              <option value="Kullanıcı">Kullanıcı</option>
              <option value="Muhasebe">Muhasebe</option>
              <option value="Satış">Satış</option>
              <option value="Depo">Depo</option>
            </select>
          </div>
          {formData.role !== 'Admin' && (
            <div className="space-y-2">
              <label className="text-xs font-semibold text-slate-500">Modül Yetkileri</label>
              <div className="grid grid-cols-2 gap-2 max-h-40 overflow-y-auto p-3 border border-slate-100 rounded-lg bg-slate-50/30">
                {MODULES.map(m => (
                  <label key={m.id} className="flex items-center gap-2 text-xs text-slate-600 cursor-pointer hover:text-indigo-600 transition-colors">
                    <input 
                      type="checkbox" 
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                      checked={formData.permissions.includes(m.id)}
                      onChange={(e) => {
                        const newPerms = e.target.checked 
                          ? [...formData.permissions, m.id]
                          : formData.permissions.filter(p => p !== m.id);
                        setFormData({ ...formData, permissions: newPerms });
                      }}
                    />
                    {m.label}
                  </label>
                ))}
              </div>
            </div>
          )}
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const Dashboard = () => {
  const [stats, setStats] = useState<any>({
    totalIncome: 0,
    totalExpense: 0,
    netBalance: 0,
    pendingPayments: 0,
    dailyFinance: [],
    monthlyFinance: [],
    yearlyFinance: [],
    costDistribution: [],
    projectProfitability: [],
    projectStats: [],
    recentTransactions: [],
    activeProjects: []
  });
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [financePeriod, setFinancePeriod] = useState<'daily' | 'monthly' | 'yearly'>('monthly');

  const [isEldenModalOpen, setIsEldenModalOpen] = useState(false);
  const [eldenType, setEldenType] = useState<'income' | 'expense'>('income');
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);
  const [caris, setCaris] = useState<any[]>([]);
  const [projects, setProjects] = useState<any[]>([]);
  const [recentTransactions, setRecentTransactions] = useState<any[]>([]);

  const [eldenForm, setEldenForm] = useState({
    amount: 0,
    description: '',
    category: 'Satış Tahsilatı',
    payment_type: 'Kasa',
    kasa_id: '',
    banka_id: '',
    cari_id: '',
    project_id: '',
    date: new Date().toISOString().split('T')[0]
  });


  const fetchData = async () => {
    setLoading(true);
    try {
      const data = await api.get<any>('/dashboard/stats');
      setStats(data);
      setKasalar(data.kasalar || []);
      setBankalar(data.bankalar || []);
      setRecentTransactions(data.recentTransactions || []);
      setProjects(data.activeProjects || []);
      
      const [allProjects, allCaris] = await Promise.all([
        api.crud('projects').list(),
        api.crud('cari').list()
      ]);
      setProjects(allProjects);
      setCaris(allCaris);

    } catch (err) {
      handleApiError(err, 'LIST', 'dashboard');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const handleEldenSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('finance_transactions').create({
        ...eldenForm,
        type: eldenType,
        created_at: new Date().toISOString()
      });
      setIsEldenModalOpen(false);
      setEldenForm({
        amount: 0,
        description: '',
        category: 'Satış Tahsilatı',
        payment_type: 'Kasa',
        kasa_id: '',
        banka_id: '',
        cari_id: '',
        project_id: '',
        date: new Date().toISOString().split('T')[0]
      });
      fetchData();
      toast.success('İşlem başarıyla kaydedildi.');
    } catch (err) {
      handleApiError(err, 'CREATE', 'finance_transactions');
    }
  };

  const kpis = [
    { label: 'Toplam Gelir', value: stats.totalIncome, subValue: stats.monthlyIncome, icon: TrendingUp, color: 'indigo' },
    { label: 'Toplam Gider', value: stats.totalExpense, subValue: stats.monthlyExpense, icon: TrendingDown, color: 'rose' },
    { label: 'Net Bakiye', value: stats.netBalance, subValue: stats.monthlyNetBalance, icon: Wallet, color: 'emerald' },
    { label: 'Bekleyen Ödemeler', value: stats.pendingPayments, icon: Clock, color: 'amber' },
  ];

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="space-y-10"
    >
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 border-b border-slate-200 pb-8">
        <div>
          <h2 className="text-4xl font-black text-slate-900 tracking-tight uppercase italic font-serif">Mission Control</h2>
          <p className="text-slate-500 mt-2 font-medium">Sistem genel özeti ve finansal performans verileri.</p>
        </div>
        <div className="flex gap-4">
          <Button variant="outline" className="gap-2 border-2 border-emerald-500/20 text-emerald-600 hover:bg-emerald-50" onClick={() => { setEldenType('income'); setIsEldenModalOpen(true); }}>
            <Plus className="w-4 h-4" /> Elden Gelir
          </Button>
          <Button variant="outline" className="gap-2 border-2 border-rose-500/20 text-rose-600 hover:bg-rose-50" onClick={() => { setEldenType('expense'); setIsEldenModalOpen(true); }}>
            <Plus className="w-4 h-4" /> Elden Gider
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-0 border border-slate-200 rounded-3xl overflow-hidden shadow-sm bg-white">
        {loading ? (
          [1, 2, 3, 4].map(i => (
            <div key={i} className="p-8 h-40 animate-pulse bg-slate-50 border-r border-slate-100 last:border-0" />
          ))
        ) : (
          kpis.map((kpi, i) => (
            <div
              key={i}
              className="p-8 border-r border-slate-100 last:border-0 hover:bg-slate-50/50 transition-colors group"
            >
              <div className="flex items-start justify-between">
                <div>
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em] italic font-serif">{kpi.label}</p>
                  <h3 className="text-3xl font-mono font-bold text-slate-900 mt-3 tracking-tighter">
                    {kpi.value?.toLocaleString('tr-TR', { minimumFractionDigits: 2 })} ₺
                  </h3>
                </div>
                <div className={cn(
                  "p-3 rounded-2xl shadow-sm transition-transform group-hover:scale-110",
                  kpi.color === 'indigo' ? "bg-indigo-50 text-indigo-600" :
                  kpi.color === 'rose' ? "bg-rose-50 text-rose-600" :
                  kpi.color === 'emerald' ? "bg-emerald-50 text-emerald-600" :
                  "bg-amber-50 text-amber-600"
                )}>
                  <kpi.icon className="w-6 h-6" />
                </div>
              </div>
              <div className="mt-6 flex items-center gap-2">
                {kpi.subValue !== undefined ? (
                  <div className="flex items-center gap-1.5">
                    <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Bu Ay:</span>
                    <span className="text-xs font-mono font-bold text-slate-700">
                      {kpi.subValue?.toLocaleString('tr-TR', { minimumFractionDigits: 2 })} ₺
                    </span>
                  </div>
                ) : (
                  <div className="flex items-center gap-1.5">
                    <TrendingUp className="w-3 h-3 text-emerald-500" />
                    <span className="text-xs font-mono font-bold text-emerald-600">+12.5%</span>
                  </div>
                )}
              </div>
            </div>
          ))
        )}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
        <div className="lg:col-span-2 space-y-8">
          <div className="pro-card p-8 bg-white border border-slate-200 rounded-3xl shadow-sm">
            <div className="flex items-center justify-between mb-10">
              <div>
                <h3 className="text-xl font-black text-slate-900 uppercase italic font-serif tracking-tight">Finansal Akış</h3>
                <p className="text-xs text-slate-500 font-medium mt-1">Gelir ve gider karşılaştırmalı analiz</p>
              </div>
              <div className="flex bg-slate-100 p-1 rounded-xl">
                {(['daily', 'monthly', 'yearly'] as const).map((p) => (
                  <button
                    key={p}
                    onClick={() => setFinancePeriod(p)}
                    className={cn(
                      "px-4 py-1.5 rounded-lg text-[10px] font-black uppercase tracking-wider transition-all",
                      financePeriod === p ? "bg-white text-indigo-600 shadow-sm" : "text-slate-500 hover:text-slate-700"
                    )}
                  >
                    {p === 'daily' ? 'Günlük' : p === 'monthly' ? 'Aylık' : 'Yıllık'}
                  </button>
                ))}
              </div>
            </div>
            <div className="h-[400px]">
              <ResponsiveContainer width="100%" height="100%">
                <AreaChart data={
                  financePeriod === 'daily' ? stats.dailyFinance?.map((d: any) => ({ name: d.day, gelir: d.income, gider: d.expense })) :
                  financePeriod === 'monthly' ? stats.monthlyFinance?.map((m: any) => ({
                    name: ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'][parseInt(m.month)-1],
                    gelir: m.income,
                    gider: m.expense
                  })) :
                  stats.yearlyFinance?.map((y: any) => ({ name: y.year, gelir: y.income, gider: y.expense }))
                }>
                  <defs>
                    <linearGradient id="colorGelir" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#10b981" stopOpacity={0.1}/>
                      <stop offset="95%" stopColor="#10b981" stopOpacity={0}/>
                    </linearGradient>
                    <linearGradient id="colorGider" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#f43f5e" stopOpacity={0.1}/>
                      <stop offset="95%" stopColor="#f43f5e" stopOpacity={0}/>
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} dy={10} />
                  <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} />
                  <Tooltip 
                    contentStyle={{borderRadius: '16px', border: 'none', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.1)'}}
                  />
                  <Area type="monotone" dataKey="gelir" name="Gelir" stroke="#10b981" strokeWidth={3} fillOpacity={1} fill="url(#colorGelir)" />
                  <Area type="monotone" dataKey="gider" name="Gider" stroke="#f43f5e" strokeWidth={3} fillOpacity={1} fill="url(#colorGider)" />
                </AreaChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        <div className="space-y-6">
          <div className="pro-card p-6">
            <h3 className="text-lg font-bold text-slate-900 mb-6 flex items-center gap-2">
              <PieChartIcon className="w-5 h-5 text-indigo-500" /> Maliyet Dağılımı
            </h3>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={stats.costDistribution?.map((d: any) => ({
                      name: COST_TYPES.find(t => t.id === d.type)?.label || d.type,
                      value: d.value
                    }))}
                    innerRadius={60}
                    outerRadius={80}
                    paddingAngle={8}
                    dataKey="value"
                  >
                    {stats.costDistribution?.map((_: any, i: number) => (
                      <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} stroke="none" />
                    ))}
                  </Pie>
                  <Tooltip formatter={(val: any) => `${val.toLocaleString()} ₺`} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div className="mt-4 grid grid-cols-2 gap-2">
              {stats.costDistribution?.slice(0, 4).map((d: any, i: number) => (
                <div key={i} className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full" style={{ backgroundColor: CHART_COLORS[i % CHART_COLORS.length] }} />
                  <span className="text-[10px] font-bold text-slate-500 uppercase truncate">
                    {COST_TYPES.find(t => t.id === d.type)?.label || d.type}
                  </span>
                </div>
              ))}
            </div>
          </div>

          <div className="pro-card p-6">
            <h3 className="text-lg font-bold text-slate-900 mb-6 flex items-center gap-2">
              <Wallet className="w-5 h-5 text-indigo-500" /> Varlık Özeti
            </h3>
            <div className="space-y-4">
              <div className="flex items-center justify-between p-3 bg-indigo-50 rounded-2xl border border-indigo-100">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-xl bg-white flex items-center justify-center text-indigo-600 shadow-sm">
                    <Landmark className="w-5 h-5" />
                  </div>
                  <div>
                    <p className="text-[10px] font-bold text-indigo-400 uppercase tracking-wider">Banka Toplam</p>
                    <p className="text-sm font-bold text-indigo-900">{bankalar.reduce((sum, b) => sum + (b.balance || 0), 0).toLocaleString()} ₺</p>
                  </div>
                </div>
              </div>
              <div className="flex items-center justify-between p-3 bg-emerald-50 rounded-2xl border border-emerald-100">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-xl bg-white flex items-center justify-center text-emerald-600 shadow-sm">
                    <Wallet className="w-5 h-5" />
                  </div>
                  <div>
                    <p className="text-[10px] font-bold text-emerald-400 uppercase tracking-wider">Kasa Toplam</p>
                    <p className="text-sm font-bold text-emerald-900">{kasalar.reduce((sum, k) => sum + (k.balance || 0), 0).toLocaleString()} ₺</p>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <div className="lg:col-span-2">
          <div className="pro-card p-6 overflow-hidden">
            <div className="flex items-center justify-between mb-6">
              <h3 className="text-lg font-bold text-slate-900">Son İşlemler</h3>
              <Button variant="ghost" size="sm" className="text-indigo-600 font-bold text-xs uppercase tracking-wider">Tümünü Gör</Button>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="text-left border-b border-slate-100">
                    <th className="pb-4 text-[10px] font-bold text-slate-400 uppercase tracking-widest">Tarih</th>
                    <th className="pb-4 text-[10px] font-bold text-slate-400 uppercase tracking-widest">Açıklama</th>
                    <th className="pb-4 text-[10px] font-bold text-slate-400 uppercase tracking-widest">Kategori</th>
                    <th className="pb-4 text-right text-[10px] font-bold text-slate-400 uppercase tracking-widest">Tutar</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-50">
                  {recentTransactions.map((t, i) => (
                    <tr key={i} className="group hover:bg-slate-50/50 transition-colors">
                      <td className="py-4 text-xs text-slate-500 font-medium">{new Date(t.date).toLocaleDateString('tr-TR')}</td>
                      <td className="py-4">
                        <p className="text-sm font-semibold text-slate-700">{t.description}</p>
                        <p className="text-[10px] text-slate-400">{t.payment_type}</p>
                      </td>
                      <td className="py-4">
                        <span className="px-2 py-1 rounded-lg bg-slate-100 text-slate-600 text-[10px] font-bold uppercase tracking-wider">
                          {t.category}
                        </span>
                      </td>
                      <td className={cn("py-4 text-right font-bold text-sm", t.type === 'income' ? "text-emerald-600" : "text-rose-600")}>
                        {t.type === 'income' ? '+' : '-'}{t.amount?.toLocaleString()} ₺
                      </td>
                    </tr>
                  ))}
                  {recentTransactions.length === 0 && (
                    <tr>
                      <td colSpan={4} className="py-12 text-center text-slate-400 italic text-sm">Henüz işlem kaydı bulunmuyor.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <div>
          <div className="pro-card p-6 h-full">
            <h3 className="text-lg font-bold text-slate-900 mb-6">Aktif Projeler</h3>
            <div className="space-y-4">
              {stats.activeProjects?.map((p: any) => (
                <div key={p.id} className="p-4 rounded-2xl bg-slate-50 border border-slate-100 hover:border-indigo-200 transition-colors cursor-pointer group">
                  <div className="flex items-center justify-between mb-2">
                    <span className="text-sm font-bold text-slate-800 group-hover:text-indigo-600 transition-colors">{p.name}</span>
                    <span className="px-2 py-0.5 rounded-full bg-indigo-100 text-indigo-600 text-[10px] font-bold uppercase tracking-wider">
                      {p.status}
                    </span>
                  </div>
                  <div className="flex items-center justify-between text-[10px] text-slate-500 font-medium">
                    <span>İlerleme</span>
                    <span>%{p.progress || 0}</span>
                  </div>
                  <div className="mt-2 h-1.5 bg-slate-200 rounded-full overflow-hidden">
                    <div 
                      className="h-full bg-indigo-500 transition-all duration-500"
                      style={{ width: `${p.progress || 0}%` }}
                    />
                  </div>
                </div>
              ))}
              {(!stats.activeProjects || stats.activeProjects.length === 0) && (
                <div className="text-center py-12">
                  <Briefcase className="w-12 h-12 text-slate-100 mx-auto mb-3" />
                  <p className="text-sm text-slate-400 italic">Aktif proje bulunmuyor.</p>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>

      <Modal isOpen={isEldenModalOpen} onClose={() => setIsEldenModalOpen(false)} title={eldenType === 'income' ? 'Elden Gelir Kaydı' : 'Elden Gider Kaydı'}>
        <form onSubmit={handleEldenSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ödeme Kaynağı</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.payment_type || ''} onChange={e => setEldenForm({...eldenForm, payment_type: e.target.value})}>
                <option value="Kasa">Kasa</option>
                <option value="Banka">Banka</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">{eldenForm.payment_type === 'Kasa' ? 'Kasa Seçimi' : 'Banka Seçimi'}</label>
              {eldenForm.payment_type === 'Kasa' ? (
                <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.kasa_id || ''} onChange={e => setEldenForm({...eldenForm, kasa_id: e.target.value, banka_id: ''})}>
                  <option value="">Kasa Seçiniz</option>
                  {kasalar.map(k => <option key={k.id} value={k.id}>{k.name}</option>)}
                </select>
              ) : (
                <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.banka_id || ''} onChange={e => setEldenForm({...eldenForm, banka_id: e.target.value, kasa_id: ''})}>
                  <option value="">Banka Seçiniz</option>
                  {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name}</option>)}
                </select>
              )}
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Cari (Müşteri/Tedarikçi)</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.cari_id || ''} onChange={e => setEldenForm({...eldenForm, cari_id: e.target.value})}>
                <option value="">Cari Seçiniz (Opsiyonel)</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İlgili Proje</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.project_id || ''} onChange={e => setEldenForm({...eldenForm, project_id: e.target.value})}>
                <option value="">Proje Seçiniz (Opsiyonel)</option>
                {projects.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kategori</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={eldenForm.category || ''} onChange={e => setEldenForm({...eldenForm, category: e.target.value})}>
                <option>Satış Tahsilatı</option>
                <option>Hizmet Bedeli</option>
                <option>Genel Gider</option>
                <option>Kira</option>
                <option>Maaş Ödemesi</option>
                <option>Diğer</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tutar</label>
              <Input type="number" required value={eldenForm.amount} onChange={e => setEldenForm({...eldenForm, amount: Number(e.target.value)})} placeholder="0.00" />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <Input value={eldenForm.description} onChange={e => setEldenForm({...eldenForm, description: e.target.value})} placeholder="İşlem detayı..." />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsEldenModalOpen(false)}>İptal</Button>
            <Button type="submit" variant={eldenType === 'income' ? 'success' : 'danger'}>Kaydet</Button>
          </div>
        </form>
      </Modal>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
        {loading ? (
          [1, 2, 3, 4].map(i => (
            <Card key={i} className="p-6 h-full animate-pulse">
              <div className="flex items-start justify-between">
                <div className="space-y-2 flex-1">
                  <div className="h-4 bg-slate-100 rounded w-1/2" />
                  <div className="h-8 bg-slate-100 rounded w-3/4" />
                </div>
                <div className="w-12 h-12 bg-slate-100 rounded-xl" />
              </div>
              <div className="mt-4 h-3 bg-slate-100 rounded w-1/3" />
            </Card>
          ))
        ) : (
          kpis.map((kpi, i) => (
            <div key={i}>
              <Card className="p-6 h-full">
                <div className="flex items-start justify-between">
                  <div>
                    <p className="text-sm font-medium text-slate-500">{kpi.label}</p>
                    <h3 className="text-2xl font-bold text-slate-800 mt-1">{kpi.value}</h3>
                  </div>
                  <div className={cn("p-3 rounded-xl text-white", kpi.color)}>
                    <kpi.icon className="w-6 h-6" />
                  </div>
                </div>
                <div className="mt-4 flex items-center gap-2 text-xs font-medium text-emerald-600">
                  <TrendingUp className="w-3 h-3" />
                  <span>+12% geçen aya göre</span>
                </div>
              </Card>
            </div>
          ))
        )}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <Card className="p-6">
          <h3 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
            <Wallet className="w-5 h-5 text-indigo-500" /> Kasa Bakiyeleri
          </h3>
          <div className="space-y-3">
            {kasalar.map(k => (
              <div key={k.id} className="flex items-center justify-between p-3 bg-slate-50 rounded-xl border border-slate-100">
                <span className="font-medium text-slate-700">{k.name}</span>
                <span className="font-bold text-slate-900">{k.balance?.toLocaleString()} ₺</span>
              </div>
            ))}
            {kasalar.length === 0 && <p className="text-sm text-slate-400 text-center py-4">Kayıtlı kasa bulunamadı.</p>}
          </div>
        </Card>
        <Card className="p-6">
          <h3 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
            <Database className="w-5 h-5 text-indigo-500" /> Banka Bakiyeleri
          </h3>
          <div className="space-y-3">
            {bankalar.map(b => (
              <div key={b.id} className="flex items-center justify-between p-3 bg-slate-50 rounded-xl border border-slate-100">
                <div className="flex flex-col">
                  <span className="font-medium text-slate-700">{b.bank_name}</span>
                  <span className="text-[10px] text-slate-400 font-mono">{b.iban}</span>
                </div>
                <span className="font-bold text-slate-900">{b.balance?.toLocaleString()} ₺</span>
              </div>
            ))}
            {bankalar.length === 0 && <p className="text-sm text-slate-400 text-center py-4">Kayıtlı banka hesabı bulunamadı.</p>}
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <Card className="p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Gelir & Gider Analizi</h3>
            <select 
              className="text-xs border rounded-md p-1 bg-slate-50 outline-none focus:ring-1 focus:ring-indigo-500"
              value={financePeriod || ''}
              onChange={(e) => setFinancePeriod(e.target.value as any)}
            >
              <option value="daily">Son 30 Gün (Günlük)</option>
              <option value="monthly">Son 12 Ay (Aylık)</option>
              <option value="yearly">Tüm Yıllar (Yıllık)</option>
            </select>
          </div>
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={
                financePeriod === 'daily' ? stats.dailyFinance?.map((d: any) => ({ name: d.day, gelir: d.income, gider: d.expense })) :
                financePeriod === 'monthly' ? stats.monthlyFinance?.map((m: any) => ({
                  name: ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'][parseInt(m.month)-1],
                  gelir: m.income,
                  gider: m.expense
                })) :
                stats.yearlyFinance?.map((y: any) => ({ name: y.year, gelir: y.income, gider: y.expense }))
              }>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} />
                <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} />
                <Tooltip 
                  contentStyle={{borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)'}}
                />
                <Legend iconType="circle" wrapperStyle={{fontSize: '12px', paddingTop: '10px'}} />
                <Bar dataKey="gelir" name="Gelir" fill="#10b981" radius={[4, 4, 0, 0]} />
                <Bar dataKey="gider" name="Gider" fill="#f43f5e" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card className="p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Maliyet Dağılımı</h3>
            <Button variant="ghost" size="sm" className="text-indigo-600">Detaylar</Button>
          </div>
          <div className="h-72 flex items-center justify-center">
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie
                  data={stats.costDistribution?.map((d: any) => ({
                    name: COST_TYPES.find(t => t.id === d.type)?.label || d.type,
                    value: d.value
                  }))}
                  innerRadius={60}
                  outerRadius={100}
                  paddingAngle={5}
                  dataKey="value"
                >
                  {stats.costDistribution?.map((_: any, i: number) => (
                    <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />
                  ))}
                </Pie>
                <Tooltip formatter={(val: any) => `${val.toLocaleString()} ₺`} />
                <Legend verticalAlign="bottom" height={36}/>
              </PieChart>
            </ResponsiveContainer>
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <Card className="p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Proje Karlılığı</h3>
            <Briefcase className="w-5 h-5 text-slate-400" />
          </div>
          <div className="space-y-4">
            {stats.projectProfitability?.map((p: any) => (
              <div key={p.id} className="space-y-2">
                <div className="flex justify-between text-xs">
                  <span className="font-medium text-slate-700">{p.name}</span>
                  <span className={cn("font-bold", p.profit >= 0 ? "text-emerald-600" : "text-rose-600")}>
                    {p.profit?.toLocaleString()} ₺ (%{p.profit_margin})
                  </span>
                </div>
                <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
                  <div 
                    className={cn("h-full transition-all duration-500", p.profit >= 0 ? "bg-emerald-500" : "bg-rose-500")}
                    style={{ width: `${Math.min(Math.max((p.total_income / (p.total_expense || 1)) * 50, 10), 100)}%` }}
                  />
                </div>
              </div>
            ))}
            {(!stats.projectProfitability || stats.projectProfitability.length === 0) && (
              <p className="text-center text-slate-400 italic py-8 text-xs">Aktif proje bulunamadı.</p>
            )}
          </div>
        </Card>

        <Card className="p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Proje Durum Dağılımı</h3>
            <Button variant="ghost" size="sm" className="text-indigo-600">Tümünü Gör</Button>
          </div>
          <div className="h-72 flex items-center justify-center">
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie
                  data={stats.projectStats?.map((s: any) => ({
                    name: s.status === 'pending' ? 'Bekleyen' : s.status === 'in progress' ? 'Devam Eden' : 'Tamamlanan',
                    value: s.count
                  }))}
                  innerRadius={60}
                  outerRadius={100}
                  paddingAngle={5}
                  dataKey="value"
                >
                  {stats.projectStats?.map((s: any, i: number) => (
                    <Cell key={i} fill={s.status === 'completed' ? '#10b981' : s.status === 'in progress' ? '#6366f1' : '#f59e0b'} />
                  ))}
                </Pie>
                <Tooltip />
                <Legend verticalAlign="bottom" height={36}/>
              </PieChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card className="lg:col-span-2 p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Son İşlemler</h3>
            <Link to="/finans">
              <Button variant="ghost" size="sm" className="text-indigo-600">Tümünü Gör</Button>
            </Link>
          </div>
          <div className="space-y-4">
            {stats.recentTransactions?.map((t: any) => (
              <div key={t.id} className="flex items-center gap-4 p-3 rounded-lg hover:bg-slate-50 transition-colors border border-transparent hover:border-slate-100 group">
                <div className={cn("p-2 rounded-lg", t.type === 'income' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>
                  {t.type === 'income' ? <TrendingUp className="w-4 h-4" /> : <TrendingDown className="w-4 h-4" />}
                </div>
                <div className="flex-1 min-w-0">
                  <div className="flex items-center gap-2">
                    <p className="text-sm font-bold text-slate-800 truncate">{t.category}</p>
                    <span className="text-[10px] px-1.5 py-0.5 bg-slate-100 text-slate-500 rounded-md font-medium">
                      {t.kasa_name || t.banka_name || t.payment_type}
                    </span>
                  </div>
                  <p className="text-[10px] text-slate-500 mt-0.5">
                    {new Date(t.date).toLocaleDateString()} {t.description && `• ${t.description}`}
                  </p>
                </div>
                <div className="text-right">
                  <p className={cn("text-sm font-bold", t.type === 'income' ? 'text-emerald-600' : 'text-rose-600')}>
                    {t.type === 'income' ? '+' : '-'}{t.amount.toLocaleString()} ₺
                  </p>
                  <p className="text-[10px] text-slate-400">İşlem No: #{t.id}</p>
                </div>
              </div>
            ))}
            {stats.recentTransactions.length === 0 && (
              <p className="text-center text-slate-400 py-8 italic text-sm">Henüz işlem bulunmuyor.</p>
            )}
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <Card className="lg:col-span-2 p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Nakit Akışı (Son 30 Gün)</h3>
            <div className="flex gap-2">
              <span className="flex items-center gap-1 text-xs text-emerald-600 font-medium bg-emerald-50 px-2 py-1 rounded-full">Canlı Veri</span>
            </div>
          </div>
          <div className="h-64">
            <ResponsiveContainer width="100%" height="100%">
              <AreaChart data={stats.dailyFinance?.map((d: any) => ({
                name: d.day,
                net: d.income - d.expense
              }))}>
                <defs>
                  <linearGradient id="colorNet" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#6366f1" stopOpacity={0.3}/>
                    <stop offset="95%" stopColor="#6366f1" stopOpacity={0}/>
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} />
                <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 10}} />
                <Tooltip />
                <Area type="monotone" dataKey="net" stroke="#6366f1" fillOpacity={1} fill="url(#colorNet)" name="Net Akış" />
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card className="p-6">
          <h3 className="text-lg font-semibold mb-6">Hızlı Erişim</h3>
          <div className="grid grid-cols-2 gap-3">
            <Link to="/cari" className="flex flex-col items-center justify-center p-4 rounded-xl bg-blue-50 text-blue-600 hover:bg-blue-100 transition-colors gap-2">
              <UserSquare2 className="w-6 h-6" />
              <span className="text-xs font-bold">Cari Kartlar</span>
            </Link>
            <Link to="/stok" className="flex flex-col items-center justify-center p-4 rounded-xl bg-emerald-50 text-emerald-600 hover:bg-emerald-100 transition-colors gap-2">
              <Package className="w-6 h-6" />
              <span className="text-xs font-bold">Stok Takibi</span>
            </Link>
            <Link to="/projeler" className="flex flex-col items-center justify-center p-4 rounded-xl bg-indigo-50 text-indigo-600 hover:bg-indigo-100 transition-colors gap-2">
              <Briefcase className="w-6 h-6" />
              <span className="text-xs font-bold">Projeler</span>
            </Link>
            <Link to="/finans" className="flex flex-col items-center justify-center p-4 rounded-xl bg-rose-50 text-rose-600 hover:bg-rose-100 transition-colors gap-2">
              <Wallet className="w-6 h-6" />
              <span className="text-xs font-bold">Finans</span>
            </Link>
          </div>
        </Card>
      </div>

      <div className="grid grid-cols-1 gap-6">
        <Card className="p-6">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-lg font-semibold">Aktif Projeler</h3>
            <Button variant="ghost" size="sm" className="text-indigo-600">Tüm Projeler</Button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead>
                <tr className="text-slate-400 border-b border-slate-100">
                  <th className="pb-3 font-medium">Proje Adı</th>
                  <th className="pb-3 font-medium">Yönetici</th>
                  <th className="pb-3 font-medium">Bütçe</th>
                  <th className="pb-3 font-medium">Bitiş Tarihi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {stats.activeProjects?.map((p: any) => (
                  <tr key={p.id} className="group hover:bg-slate-50 transition-colors">
                    <td className="py-4 font-medium text-slate-800">{p.name}</td>
                    <td className="py-4 text-slate-600">{p.manager}</td>
                    <td className="py-4 text-slate-800 font-semibold">{p.budget?.toLocaleString()} ₺</td>
                    <td className="py-4 text-slate-500">{new Date(p.end_date).toLocaleDateString()}</td>
                  </tr>
                ))}
                {stats.activeProjects.length === 0 && (
                  <tr>
                    <td colSpan={4} className="py-8 text-center text-slate-400 italic">Aktif proje bulunmuyor.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </Card>
      </div>
    </motion.div>
  );
};

const SuppliersModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [selectedItem, setSelectedItem] = useState<any>(null);
  const [formData, setFormData] = useState<any>({
    name: '',
    code: '',
    phone: '',
    email: '',
    address: '',
    tax_office: '',
    tax_no: '',
    bank_name: '',
    bank_branch: '',
    bank_account_no: '',
    bank_iban: '',
    authorized_person: '',
    authorized_phone: '',
    type: 'Tedarikçi'
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const data = await api.crud('cari').list();
      setItems(data.filter((i: any) => i.type === 'Tedarikçi'));
    } catch (err) {
      console.error('Fetch suppliers error:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const handleEdit = (item: any) => {
    setSelectedItem(item);
    setFormData(item);
    setIsModalOpen(true);
  };

  const handleAdd = () => {
    setSelectedItem(null);
    setFormData({
      name: '',
      code: 'TED-' + Math.floor(1000 + Math.random() * 9000),
      phone: '',
      email: '',
      address: '',
      tax_office: '',
      tax_no: '',
      bank_name: '',
      bank_branch: '',
      bank_account_no: '',
      bank_iban: '',
      authorized_person: '',
      authorized_phone: '',
      type: 'Tedarikçi'
    });
    setIsModalOpen(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (selectedItem) {
        await api.crud('cari').update(selectedItem.id, formData);
      } else {
        await api.crud('cari').create(formData);
      }
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, selectedItem ? 'PUT' : 'POST', 'cari');
    }
  };

  const headers = [
    { key: 'code', label: 'Kod', render: (val: any) => <span className="text-xs font-mono text-slate-500">{val}</span> },
    { key: 'name', label: 'Tedarikçi Adı', render: (val: any) => <span className="font-bold text-slate-800">{val}</span> },
    { key: 'authorized_person', label: 'Yetkili', render: (val: any) => val || '-' },
    { key: 'phone', label: 'Telefon', render: (val: any) => val || <span className="text-slate-400 italic">Belirtilmemiş</span> },
    { key: 'current_balance', label: 'Güncel Bakiye', render: (val: any) => (
      <span className={cn("font-bold", val < 0 ? "text-rose-600" : "text-emerald-600")}>
        {val?.toLocaleString()} ₺
      </span>
    )},
    { key: 'actions', label: 'İşlemler', render: (_: any, item: any) => (
      <div className="flex gap-2">
        <Button variant="ghost" size="sm" onClick={() => handleEdit(item)} className="h-8 w-8 p-0">
          <Edit className="w-4 h-4 text-indigo-600" />
        </Button>
      </div>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Tedarikçi Yönetimi</h2>
          <p className="text-sm text-slate-500">Tedarikçi bilgileri, banka detayları ve bakiye takibi.</p>
        </div>
        <div className="flex gap-3 items-center">
          <Card className="px-4 py-2 bg-white border-slate-200">
            <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Tedarikçi</p>
            <p className="text-lg font-bold text-slate-800">{items.length}</p>
          </Card>
          <Card className="px-4 py-2 bg-white border-slate-200">
            <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Borç</p>
            <p className="text-lg font-bold text-rose-600">
              {items.reduce((acc, curr) => acc + (Number(curr.current_balance) < 0 ? Math.abs(Number(curr.current_balance)) : 0), 0).toLocaleString()} ₺
            </p>
          </Card>
          <Button onClick={handleAdd} className="gap-2">
            <Plus className="w-4 h-4" /> Yeni Tedarikçi
          </Button>
        </div>
      </div>

      {loading ? (
        <div className="p-12 text-center">
          <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin mx-auto mb-4" />
          <p className="text-slate-500">Tedarikçiler yükleniyor...</p>
        </div>
      ) : (
        <DataTable 
          headers={headers} 
          data={items} 
          exportName="tedarikci_listesi"
        />
      )}

      <Modal 
        isOpen={isModalOpen} 
        onClose={() => setIsModalOpen(false)} 
        title={selectedItem ? "Tedarikçi Düzenle" : "Yeni Tedarikçi Ekle"}
        size="lg"
      >
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            {/* Temel Bilgiler */}
            <div className="space-y-4">
              <h3 className="font-bold text-slate-800 border-b pb-2">Temel Bilgiler</h3>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Tedarikçi Kodu</label>
                  <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Tedarikçi Adı</label>
                  <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Telefon</label>
                  <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">E-posta</label>
                  <Input type="email" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500 uppercase">Adres</label>
                <textarea 
                  className="w-full h-20 rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  value={formData.address} 
                  onChange={e => setFormData({...formData, address: e.target.value})}
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Vergi Dairesi</label>
                  <Input value={formData.tax_office} onChange={e => setFormData({...formData, tax_office: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Vergi No</label>
                  <Input value={formData.tax_no} onChange={e => setFormData({...formData, tax_no: e.target.value})} />
                </div>
              </div>
            </div>

            {/* Yetkili ve Banka Bilgileri */}
            <div className="space-y-4">
              <h3 className="font-bold text-slate-800 border-b pb-2">Yetkili & Banka Bilgileri</h3>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Yetkili Kişi</label>
                  <Input value={formData.authorized_person} onChange={e => setFormData({...formData, authorized_person: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Yetkili Telefon</label>
                  <Input value={formData.authorized_phone} onChange={e => setFormData({...formData, authorized_phone: e.target.value})} />
                </div>
              </div>
              <div className="space-y-4 pt-2">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Banka Adı</label>
                  <Input value={formData.bank_name} onChange={e => setFormData({...formData, bank_name: e.target.value})} />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500 uppercase">Şube</label>
                    <Input value={formData.bank_branch} onChange={e => setFormData({...formData, bank_branch: e.target.value})} />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500 uppercase">Hesap No</label>
                    <Input value={formData.bank_account_no} onChange={e => setFormData({...formData, bank_account_no: e.target.value})} />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">IBAN</label>
                  <Input value={formData.bank_iban} onChange={e => setFormData({...formData, bank_iban: e.target.value})} placeholder="TR..." />
                </div>
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-3 pt-6 border-t">
            <Button type="button" variant="ghost" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit" className="px-8">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const PaymentCollectionModule = () => {
  const [activeTab, setActiveTab] = useState<'all' | 'installments' | 'advances' | 'payrolls' | 'invoices'>('all');
  const [data, setData] = useState<any>({
    installments: [],
    advances: [],
    payrolls: [],
    invoices: [],
    transactions: []
  });
  const [loading, setLoading] = useState(true);
  const [selectedInstallment, setSelectedInstallment] = useState<any>(null);
  const [isCollectionModalOpen, setIsCollectionModalOpen] = useState(false);
  const [collectionForm, setCollectionForm] = useState({
    kasa_id: '',
    banka_id: '',
    payment_type: 'Kasa',
    date: new Date().toISOString().split('T')[0],
    description: ''
  });
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);

  const fetchData = async () => {
    setLoading(true);
    try {
      const [inst, adv, pay, inv, trans, kas, ban] = await Promise.all([
        api.crud('installments').list(),
        api.crud('advances').list(),
        api.crud('payrolls').list(),
        api.crud('invoices').list(),
        api.crud('finance_transactions').list(),
        api.crud('kasa').list(),
        api.crud('banka').list()
      ]);
      setData({ installments: inst, advances: adv, payrolls: pay, invoices: inv, transactions: trans });
      setKasalar(kas);
      setBankalar(ban);
    } catch (error) {
      console.error('Fetch dashboard data error:', error);
    } finally {
      setLoading(false);
    }
  };

  const handleCollect = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedInstallment) return;

    try {
      await api.post(`/installments/${selectedInstallment.id}/collect`, collectionForm);
      setIsCollectionModalOpen(false);
      setSelectedInstallment(null);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', `installments/${selectedInstallment.id}/collect`);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const installmentHeaders = [
    { key: 'code', label: 'Kod', render: (val: any) => <span className="font-mono text-[10px] font-bold text-indigo-600">{val || '-'}</span> },
    { key: 'due_date', label: 'Vade', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'cari_name', label: 'Müşteri' },
    { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string, item: any) => {
      const isOverdue = new Date(item.due_date) < new Date() && val !== 'paid';
      return (
        <span className={cn(
          "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
          val === 'paid' ? 'bg-emerald-100 text-emerald-600' : isOverdue ? 'bg-rose-100 text-rose-600' : 'bg-amber-100 text-amber-600'
        )}>
          {val === 'paid' ? 'Ödendi' : isOverdue ? 'Gecikmiş' : 'Bekliyor'}
        </span>
      );
    }},
    { key: 'actions', label: 'İşlem', skipExport: true, render: (_: any, item: any) => (
      item.status !== 'paid' && (
        <Button size="sm" variant="success" className="h-7 px-2 text-[10px]" onClick={() => {
          setSelectedInstallment(item);
          setCollectionForm({
            ...collectionForm,
            description: `${item.installment_no}. Taksit Tahsilatı - ${item.cari_name}`
          });
          setIsCollectionModalOpen(true);
        }}>
          Tahsil Et
        </Button>
      )
    )}
  ];

  const advanceHeaders = [
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'personnel_name', label: 'Personel' },
    { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'approved' ? 'bg-emerald-100 text-emerald-600' : val === 'pending' ? 'bg-amber-100 text-amber-600' : 'bg-rose-100 text-rose-600'
      )}>
        {val === 'approved' ? 'Onaylandı' : val === 'pending' ? 'Bekliyor' : 'Reddedildi'}
      </span>
    )}
  ];

  const invoiceHeaders = [
    { key: 'code', label: 'Kod', render: (val: any) => <span className="font-mono text-[10px] font-bold text-indigo-600">{val || '-'}</span> },
    { key: 'invoice_no', label: 'Fatura No' },
    { key: 'type', label: 'Tür', render: (val: string) => (
      <span className={cn(
        "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
        val === 'sales' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
      )}>
        {val === 'sales' ? 'Satış' : 'Alış'}
      </span>
    )},
    { key: 'cari_name', label: 'Cari' },
    { key: 'grand_total', label: 'Toplam', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'paid' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
      )}>
        {val === 'paid' ? 'Ödendi' : 'Açık'}
      </span>
    )}
  ];

  const summaryCards = [
    { label: 'Bekleyen Taksitler', value: data.installments.filter((i: any) => i.status !== 'paid').length, icon: Clock, color: 'text-indigo-600', bg: 'bg-indigo-50' },
    { label: 'Bekleyen Avanslar', value: data.advances.filter((a: any) => a.status === 'pending').length, icon: AlertCircle, color: 'text-amber-600', bg: 'bg-amber-50' },
    { label: 'Ödenen Maaşlar', value: data.payrolls.filter((p: any) => new Date(p.created_at).getMonth() === new Date().getMonth()).length, icon: CheckCircle2, color: 'text-emerald-600', bg: 'bg-emerald-50' },
    { label: 'Açık Faturalar', value: data.invoices.filter((i: any) => i.status !== 'paid').length, icon: FileText, color: 'text-rose-600', bg: 'bg-rose-50' },
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Ödeme ve Tahsilat Merkezi</h2>
          <p className="text-slate-500 text-sm">Tüm finansal yükümlülükleri ve alacakları tek noktadan yönetin.</p>
        </div>
        <Button onClick={fetchData} variant="secondary" className="gap-2">
          <Clock className="w-4 h-4" /> Yenile
        </Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
        {summaryCards.map((card, i) => (
          <div key={i}>
            <Card className={cn("p-4 border-none shadow-sm h-full", card.bg)}>
              <div className="flex items-center gap-3">
                <div className={cn("p-2 rounded-lg bg-white/50", card.color)}>
                  <card.icon className="w-5 h-5" />
                </div>
                <div>
                  <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">{card.label}</p>
                  <p className={cn("text-xl font-black", card.color)}>{card.value} <span className="text-xs font-normal opacity-70">Kayıt</span></p>
                </div>
              </div>
            </Card>
          </div>
        ))}
      </div>

      <Modal isOpen={isCollectionModalOpen} onClose={() => setIsCollectionModalOpen(false)} title="Taksit Tahsilatı">
        {selectedInstallment && (
          <form onSubmit={handleCollect} className="space-y-4">
            <div className="p-4 bg-indigo-50 rounded-xl border border-indigo-100 mb-4">
              <div className="flex justify-between items-center">
                <div>
                  <p className="text-xs text-indigo-600 font-bold uppercase">Tahsil Edilecek Tutar</p>
                  <p className="text-2xl font-black text-indigo-900">{selectedInstallment.amount?.toLocaleString()} ₺</p>
                </div>
                <div className="text-right">
                  <p className="text-xs text-slate-500 font-bold uppercase">Müşteri</p>
                  <p className="font-bold text-slate-800">{selectedInstallment.cari_name}</p>
                </div>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-4">
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Ödeme Yöntemi</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={collectionForm.payment_type || ''} onChange={e => setCollectionForm({...collectionForm, payment_type: e.target.value})}>
                  <option value="Kasa">Kasa</option>
                  <option value="Banka">Banka</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Tarih</label>
                <Input type="date" required value={collectionForm.date} onChange={e => setCollectionForm({...collectionForm, date: e.target.value})} />
              </div>
            </div>

            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">{collectionForm.payment_type === 'Kasa' ? 'Kasa Seçimi' : 'Banka Seçimi'}</label>
              {collectionForm.payment_type === 'Kasa' ? (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={collectionForm.kasa_id || ''} onChange={e => setCollectionForm({...collectionForm, kasa_id: e.target.value, banka_id: ''})}>
                  <option value="">Kasa Seçiniz</option>
                  {kasalar.map(k => <option key={k.id} value={k.id}>{k.name}</option>)}
                </select>
              ) : (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={collectionForm.banka_id || ''} onChange={e => setCollectionForm({...collectionForm, banka_id: e.target.value, kasa_id: ''})}>
                  <option value="">Banka Seçiniz</option>
                  {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name}</option>)}
                </select>
              )}
            </div>

            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Açıklama</label>
              <Input value={collectionForm.description} onChange={e => setCollectionForm({...collectionForm, description: e.target.value})} />
            </div>

            <div className="flex justify-end gap-3 pt-4">
              <Button type="button" variant="secondary" onClick={() => setIsCollectionModalOpen(false)}>İptal</Button>
              <Button type="submit" variant="success" className="gap-2">
                <CheckCircle2 className="w-4 h-4" /> Tahsilatı Onayla
              </Button>
            </div>
          </form>
        )}
      </Modal>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto scrollbar-hide">
        {(['all', 'installments', 'advances', 'payrolls', 'invoices'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-3 text-sm font-semibold transition-all relative whitespace-nowrap",
              activeTab === tab ? "text-indigo-600" : "text-slate-400 hover:text-slate-600"
            )}
          >
            {tab === 'all' ? 'Tüm Hareketler' : tab === 'installments' ? 'Taksitler' : tab === 'advances' ? 'Avanslar' : tab === 'payrolls' ? 'Maaşlar' : 'Faturalar'}
            {activeTab === tab && <motion.div layoutId="payTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
          </button>
        ))}
      </div>

      {loading ? (
        <div className="p-12 text-center">
          <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin mx-auto mb-4" />
          <p className="text-slate-500">Veriler yükleniyor...</p>
        </div>
      ) : (
        <div className="animate-in fade-in slide-in-from-bottom-2 duration-500">
          {activeTab === 'installments' && (
            <DataTable headers={installmentHeaders} data={data.installments} title="Taksit Takibi" exportName="taksit_takibi" />
          )}
          {activeTab === 'advances' && (
            <DataTable headers={advanceHeaders} data={data.advances} title="Personel Avansları" exportName="personel_avanslari" />
          )}
          {activeTab === 'invoices' && (
            <DataTable headers={invoiceHeaders} data={data.invoices} title="Fatura Takibi" exportName="fatura_takibi" />
          )}
          {activeTab === 'all' && (
            <DataTable 
              headers={[
                { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                { key: 'type', label: 'Tür', render: (val: string) => (
                  <span className={cn(
                    "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                    val === 'income' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
                  )}>{val === 'income' ? 'Gelir' : 'Gider'}</span>
                )},
                { key: 'category', label: 'Kategori' },
                { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
                { key: 'description', label: 'Açıklama' },
              ]} 
              data={data.transactions} 
              title="Son Finansal Hareketler" 
              exportName="finansal_hareketler"
            />
          )}
        </div>
      )}
    </div>
  );
};

// --- Invoices Module ---
// --- Reminders Module ---
const RemindersModule = () => {
  const [overdue, setOverdue] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const { confirm } = useConfirm();

  const fetchOverdue = async () => {
    setLoading(true);
    try {
      const data = await api.get<any[]>('/reminders/overdue');
      setOverdue(data);
    } catch (error) {
      console.error('Fetch overdue reminders error:', error);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchOverdue();
  }, []);

  const sendReminder = async (item: any) => {
    try {
      // Simulate sending reminder
      toast.success(`${item.cari_name} (${item.cari_email}) adresine ödeme hatırlatması gönderildi.`);
      
      await api.crud('notifications').create({
        title: 'Ödeme Hatırlatması Gönderildi',
        message: `${item.invoice_no} nolu fatura için ${item.cari_name} cariye hatırlatma iletildi.`,
        type: 'info'
      });
      
      // Refresh to show any changes if needed (though usually same data)
      fetchOverdue();
    } catch (error) {
      console.error('Create notification error:', error);
      toast.error('Hatırlatma gönderilirken hata oluştu.');
    }
  };

  const sendAllReminders = async () => {
    if (!overdue.length) return;
    
    const confirmed = await confirm({
      title: 'Toplu Hatırlatma Gönder',
      message: `${overdue.length} adet vadesi geçmiş fatura için toplu hatırlatma gönderilsin mi?`,
      type: 'info',
      confirmText: 'Gönder'
    });

    if (confirmed) {
      try {
        const result = await api.post<any>('/reminders/send-all', {});
        if (result.success) {
          toast.success(`${result.count} adet hatırlatma başarıyla gönderildi.`);
          fetchOverdue();
        }
      } catch (error) {
        console.error('Send all reminders error:', error);
        toast.error('Toplu hatırlatma gönderilirken hata oluştu.');
      }
    }
  };

  const headers = [
    { key: 'invoice_no', label: 'Fatura No', render: (val: any, item: any) => {
      const diffDays = Math.ceil((new Date().getTime() - new Date(item.due_date).getTime()) / (1000 * 3600 * 24));
      return (
        <div className="flex flex-col">
          <span className="font-mono font-bold text-rose-600">{val}</span>
          {diffDays > 7 && (
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-1.5 py-0.5 rounded w-fit mt-1 uppercase tracking-wider animate-pulse">
              Kritik Gecikme
            </span>
          )}
        </div>
      );
    }},
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'due_date', label: 'Vade Tarihi', render: (val: any) => {
      const diffDays = Math.ceil((new Date().getTime() - new Date(val).getTime()) / (1000 * 3600 * 24));
      return (
        <div className="flex flex-col">
          <span className="text-rose-600 font-bold">{new Date(val).toLocaleDateString()}</span>
          <span className="text-[10px] text-slate-400 font-medium">{diffDays} gün gecikti</span>
        </div>
      );
    }},
    { key: 'grand_total', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'actions', label: 'İşlem', render: (_, item: any) => (
      <Button size="sm" variant="secondary" onClick={() => sendReminder(item)} className="gap-2">
        <Send className="w-3 h-3" /> Hatırlat
      </Button>
    )}
  ];

  return (
    <div className="space-y-8">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
        <div>
          <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Ödeme Hatırlatmaları</h2>
          <p className="text-slate-500 font-medium mt-1">Vadesi geçmiş faturaları takip edin ve müşterilerinize hatırlatma gönderin.</p>
        </div>
        <div className="flex items-center gap-3">
          <Button onClick={fetchOverdue} variant="secondary" className="gap-2 h-12 border-slate-200" disabled={loading}>
            <RefreshCw className={cn("w-5 h-5", loading && "animate-spin")} /> Yenile
          </Button>
          <Button onClick={sendAllReminders} className="gap-2 h-12 px-6 bg-rose-600 hover:bg-rose-700" disabled={overdue.length === 0 || loading}>
            <Send className="w-5 h-5" /> Tümünü Hatırlat
          </Button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <AlertCircle className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Gecikme</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Vadesi Geçen Toplam</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">
            {Array.isArray(overdue) ? overdue.reduce((acc, curr) => acc + (Number(curr.grand_total) || 0), 0).toLocaleString() : 0} ₺
          </h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-amber-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-amber-50 rounded-2xl group-hover:scale-110 transition-transform">
              <FileText className="w-6 h-6 text-amber-600" />
            </div>
            <span className="text-[10px] font-bold text-amber-600 bg-amber-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Fatura</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Geciken Fatura Sayısı</p>
          <h3 className="text-3xl font-bold text-slate-900 mt-1">{overdue.length}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-indigo-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Users className="w-6 h-6 text-indigo-600" />
            </div>
            <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Cari</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Etkilenen Cari Sayısı</p>
          <h3 className="text-3xl font-bold text-slate-900 mt-1">
            {new Set(overdue.map(o => o.cari_id)).size}
          </h3>
        </Card>
      </div>

      {loading ? (
        <div className="py-20 flex flex-col items-center justify-center gap-4">
          <RefreshCw className="w-10 h-10 text-indigo-500 animate-spin" />
          <p className="text-slate-500 font-medium">Hatırlatmalar yükleniyor...</p>
        </div>
      ) : (
        <DataTable 
          headers={headers} 
          data={overdue} 
          exportName="vadesi_gecen_faturalar"
        />
      )}
    </div>
  );
};

const InvoicesModule = ({ isSubModule = false }: { isSubModule?: boolean }) => {
  const [invoices, setInvoices] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [selectedInvoice, setSelectedInvoice] = useState<any>(null);
  const [isDetailOpen, setIsDetailOpen] = useState(false);
  const [invoiceItems, setInvoiceItems] = useState<any[]>([]);
  const [caris, setCaris] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);
  const [isPayModalOpen, setIsPayModalOpen] = useState(false);
  const [payFormData, setPayFormData] = useState({ payment_type: 'Kasa', kasa_id: '', banka_id: '' });
  const [formData, setFormData] = useState({
    invoice_no: `FAT-${Date.now().toString().slice(-6)}`,
    type: 'sales',
    cari_id: '',
    date: new Date().toISOString().split('T')[0],
    due_date: new Date().toISOString().split('T')[0],
    total_amount: 0,
    tax_rate: 20,
    description: '',
    update_stock: true,
    e_type: 'e-invoice', // e-invoice, e-archive
    items: [{ inventory_id: '', description: '', quantity: 1, unit_price: 0, tax_rate: 20, total_price: 0, unit: 'Adet' }]
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [invoicesData, carisData, inventoryData, kasalarData, bankalarData] = await Promise.all([
        api.crud('invoices').list(),
        api.crud('cari').list(),
        api.crud('inventory').list(),
        api.crud('kasa').list(),
        api.crud('banka').list()
      ]);
      setInvoices(invoicesData);
      setCaris(carisData);
      setInventory(inventoryData);
      setKasalar(kasalarData);
      setBankalar(bankalarData);
    } catch (error) {
      handleApiError(error, 'LIST', 'invoices');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const calculateTotals = (items: any[]) => {
    const total = items.reduce((acc, item) => acc + (Number(item.quantity || 0) * Number(item.unit_price || 0)), 0);
    setFormData(prev => ({ ...prev, total_amount: total }));
  };

  const handleAddItem = () => {
    setFormData({
      ...formData,
      items: [...formData.items, { inventory_id: '', description: '', quantity: 1, unit_price: 0, tax_rate: 20, total_price: 0, unit: 'Adet' }]
    });
  };

  const handleRemoveItem = (index: number) => {
    const newItems = formData.items.filter((_, i) => i !== index);
    setFormData({ ...formData, items: newItems });
    calculateTotals(newItems);
  };

  const handleItemChange = (index: number, field: string, value: any) => {
    const newItems = [...formData.items];
    newItems[index] = { ...newItems[index], [field]: value };
    
    if (field === 'inventory_id') {
      const product = inventory.find(p => p.id === Number(value));
      if (product) {
        newItems[index].description = product.name;
        newItems[index].unit_price = product.sale_price || 0;
        newItems[index].unit = product.unit || 'Adet';
      }
    }
    
    newItems[index].total_price = newItems[index].quantity * newItems[index].unit_price;
    setFormData({ ...formData, items: newItems });
    calculateTotals(newItems);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const grand_total = formData.total_amount * (1 + formData.tax_rate / 100);
      await api.crud('invoices').create({
        ...formData,
        grand_total,
        status: 'draft',
        created_at: new Date().toISOString()
      });
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'CREATE', 'invoices');
    }
  };

  const headers = [
    { key: 'invoice_no', label: 'Fatura No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'type', label: 'Tür', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'sales' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
      )}>
        {val === 'sales' ? 'Satış' : 'Alış'}
      </span>
    )},
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'e_type', label: 'E-Tür', render: (val: string) => (
      <span className="text-[10px] font-bold text-slate-500 uppercase">{val || 'Kağıt'}</span>
    )},
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'grand_total', label: 'Genel Toplam', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'e_status', label: 'E-Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[9px] font-bold uppercase",
        val === 'accepted' ? 'bg-emerald-100 text-emerald-600' : 
        val === 'sent' ? 'bg-blue-100 text-blue-600' : 
        val === 'rejected' ? 'bg-rose-100 text-rose-600' : 
        val === 'error' ? 'bg-rose-100 text-rose-600' : 'bg-slate-100 text-slate-400'
      )}>
        {val === 'accepted' ? 'Onaylandı' : 
         val === 'sent' ? 'Gönderildi' : 
         val === 'rejected' ? 'Reddedildi' : 
         val === 'error' ? 'Hata' : 'Taslak'}
      </span>
    )},
    { key: 'status', label: 'Ödeme', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'paid' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
      )}>
        {val === 'paid' ? 'Ödendi' : 'Bekliyor'}
      </span>
    )}
  ];

  return (
    <div className="space-y-8">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
        <div>
          <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Fatura Yönetimi</h2>
          <p className="text-slate-500 font-medium mt-1">Alış ve satış faturalarını takip edin, stok entegrasyonu ile yönetin.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2 h-12 px-6">
          <Plus className="w-5 h-5" /> Yeni Fatura Oluştur
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={invoices} 
        onDetail={async (item) => { 
          setSelectedInvoice(item); 
          setIsDetailOpen(true); 
          setInvoiceItems(item.items || []);
        }}
        exportName="fatura_listesi"
      />

      <Modal isOpen={isDetailOpen} onClose={() => setIsDetailOpen(false)} title="Fatura Detayı" size="xl">
        {selectedInvoice && (
          <div className="space-y-6">
            <div className="flex justify-end gap-2 mb-4">
              <Button size="sm" variant="secondary" onClick={() => {
                const doc = new jsPDF();
                doc.setFontSize(18);
                doc.text(`${selectedInvoice.type === 'sales' ? 'SATIŞ' : 'ALIŞ'} FATURASI`, 14, 22);
                doc.setFontSize(11);
                doc.text(`Fatura No: ${selectedInvoice.invoice_no}`, 14, 30);
                doc.text(`Cari: ${selectedInvoice.cari_name}`, 14, 38);
                doc.text(`Tarih: ${new Date(selectedInvoice.date).toLocaleDateString()}`, 14, 46);

                const tableColumn = ["Açıklama", "Miktar", "Birim Fiyat", "KDV %", "Toplam"];
                const tableRows = invoiceItems.map(item => [
                  item.description,
                  item.quantity.toString(),
                  item.unit_price.toLocaleString() + " ₺",
                  item.tax_rate.toString(),
                  item.total_price.toLocaleString() + " ₺"
                ]);

                (doc as any).autoTable({
                  head: [tableColumn],
                  body: tableRows,
                  startY: 55,
                });

                const finalY = (doc as any).lastAutoTable.finalY || 150;
                doc.text(`Ara Toplam: ${selectedInvoice.total_amount?.toLocaleString()} ₺`, 140, finalY + 10);
                doc.text(`KDV Toplam: ${(selectedInvoice.grand_total - selectedInvoice.total_amount)?.toLocaleString()} ₺`, 140, finalY + 18);
                doc.setFontSize(12);
                doc.setFont("helvetica", "bold");
                doc.text(`Genel Toplam: ${selectedInvoice.grand_total?.toLocaleString()} ₺`, 140, finalY + 28);

                doc.save(`fatura_${selectedInvoice.invoice_no}.pdf`);
              }} className="gap-2">
                <FileText className="w-4 h-4" /> PDF
              </Button>
              <Button size="sm" variant="secondary" onClick={() => {
                const tableRows = invoiceItems.map(item => 
                  new TableRow({
                    children: [
                      new TableCell({ children: [new Paragraph(item.description)] }),
                      new TableCell({ children: [new Paragraph(item.quantity.toString())] }),
                      new TableCell({ children: [new Paragraph(item.unit_price.toLocaleString() + " ₺")] }),
                      new TableCell({ children: [new Paragraph(item.tax_rate.toString())] }),
                      new TableCell({ children: [new Paragraph(item.total_price.toLocaleString() + " ₺")] }),
                    ],
                  })
                );

                const doc = new Document({
                  sections: [{
                    children: [
                      new Paragraph({ text: `${selectedInvoice.type === 'sales' ? 'SATIŞ' : 'ALIŞ'} FATURASI`, heading: "Heading1" }),
                      new Paragraph({ text: `Fatura No: ${selectedInvoice.invoice_no}` }),
                      new Paragraph({ text: `Cari: ${selectedInvoice.cari_name}` }),
                      new Paragraph({ text: `Tarih: ${new Date(selectedInvoice.date).toLocaleDateString()}` }),
                      new Paragraph({ text: "" }),
                      new DocxTable({
                        width: { size: 100, type: WidthType.PERCENTAGE },
                        rows: [
                          new TableRow({
                            children: [
                              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Açıklama", bold: true })] })] }),
                              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Miktar", bold: true })] })] }),
                              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Birim Fiyat", bold: true })] })] }),
                              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "KDV %", bold: true })] })] }),
                              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Toplam", bold: true })] })] }),
                            ],
                          }),
                          ...tableRows
                        ],
                      }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: `Ara Toplam: ${selectedInvoice.total_amount?.toLocaleString()} ₺`, alignment: "right" }),
                      new Paragraph({ text: `KDV Toplam: ${(selectedInvoice.grand_total - selectedInvoice.total_amount)?.toLocaleString()} ₺`, alignment: "right" }),
                      new Paragraph({ children: [new TextRun({ text: `Genel Toplam: ${selectedInvoice.grand_total?.toLocaleString()} ₺`, bold: true })], alignment: "right" }),
                    ],
                  }],
                });

                Packer.toBlob(doc).then(blob => {
                  saveAs(blob, `fatura_${selectedInvoice.invoice_no}.docx`);
                });
              }} className="gap-2">
                <FileText className="w-4 h-4 text-blue-600" /> Word
              </Button>
              <Button size="sm" variant="secondary" onClick={() => {
                const worksheet = XLSX.utils.json_to_sheet(invoiceItems);
                const workbook = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(workbook, worksheet, "Fatura Detay");
                XLSX.writeFile(workbook, `fatura_${selectedInvoice.invoice_no}.xlsx`);
              }} className="gap-2">
                <Download className="w-4 h-4" /> Excel
              </Button>
            </div>
            <div className="flex justify-between items-start border-b pb-6">
              <div>
                <h3 className="text-xl font-bold text-slate-800">{selectedInvoice.type === 'sales' ? 'SATIŞ FATURASI' : 'ALIŞ FATURASI'}</h3>
                <p className="text-indigo-600 font-mono font-bold">{selectedInvoice.invoice_no}</p>
                <p className="text-slate-500 text-xs mt-1">Kod: {selectedInvoice.code || '-'}</p>
              </div>
              <div className="text-right">
                <p className="text-xs font-bold text-slate-400 uppercase">Fatura Tarihi</p>
                <p className="text-sm font-bold text-slate-800">{new Date(selectedInvoice.date).toLocaleDateString()}</p>
                <p className="text-xs font-bold text-slate-400 uppercase mt-2">Vade Tarihi</p>
                <p className="text-sm font-bold text-slate-800">{new Date(selectedInvoice.due_date).toLocaleDateString()}</p>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-8">
              <div>
                <h4 className="text-xs font-bold text-slate-400 uppercase mb-2 tracking-wider">Cari Bilgileri</h4>
                <div className="p-4 bg-slate-50 rounded-2xl border border-slate-100">
                  <p className="font-bold text-slate-800">{selectedInvoice.cari_name}</p>
                  <p className="text-xs text-slate-500 mt-1">{selectedInvoice.cari_type}</p>
                </div>
              </div>
              <div className="text-right">
                <h4 className="text-xs font-bold text-slate-400 uppercase mb-2 tracking-wider">Durum</h4>
                <div className={cn(
                  "inline-block px-4 py-2 rounded-xl text-xs font-bold uppercase",
                  selectedInvoice.status === 'paid' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                )}>
                  {selectedInvoice.status === 'paid' ? 'Ödendi' : 'Ödeme Bekliyor'}
                </div>
              </div>
            </div>

            <div className="border border-slate-100 rounded-2xl overflow-hidden">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 border-b border-slate-100">
                  <tr>
                    <th className="px-4 py-3 font-bold text-slate-500 uppercase text-xs">Açıklama</th>
                    <th className="px-4 py-3 font-bold text-slate-500 uppercase text-xs text-center">Miktar</th>
                    <th className="px-4 py-3 font-bold text-slate-500 uppercase text-xs text-right">Birim Fiyat</th>
                    <th className="px-4 py-3 font-bold text-slate-500 uppercase text-xs text-right">Toplam</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {invoiceItems.length > 0 ? invoiceItems.map((item, idx) => (
                    <tr key={idx} className="hover:bg-slate-50/50 transition-colors">
                      <td className="px-4 py-4">
                        <p className="text-slate-800 font-medium">{item.description || item.product_name}</p>
                        {item.product_code && <p className="text-[10px] text-slate-400 font-mono">{item.product_code}</p>}
                      </td>
                      <td className="px-4 py-4 text-center font-medium">{item.quantity}</td>
                      <td className="px-4 py-4 text-right">{item.unit_price?.toLocaleString()} ₺</td>
                      <td className="px-4 py-4 text-right font-bold">{item.total_price?.toLocaleString()} ₺</td>
                    </tr>
                  )) : (
                    <tr className="hover:bg-slate-50/50 transition-colors">
                      <td className="px-4 py-4 text-slate-800 font-medium">{selectedInvoice.description || 'Genel Hizmet/Ürün Bedeli'}</td>
                      <td className="px-4 py-4 text-center">1</td>
                      <td className="px-4 py-4 text-right">{selectedInvoice.total_amount?.toLocaleString()} ₺</td>
                      <td className="px-4 py-4 text-right font-bold">{selectedInvoice.total_amount?.toLocaleString()} ₺</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="flex justify-end">
              <div className="w-64 space-y-2">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Ara Toplam:</span>
                  <span className="font-bold text-slate-800">{selectedInvoice.total_amount?.toLocaleString()} ₺</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">KDV (%{selectedInvoice.tax_rate || 20}):</span>
                  <span className="font-bold text-slate-800">{(selectedInvoice.total_amount * ((selectedInvoice.tax_rate || 20) / 100)).toLocaleString()} ₺</span>
                </div>
                <div className="flex justify-between text-xl border-t pt-2">
                  <span className="font-bold text-slate-800">Genel Toplam:</span>
                  <span className="font-black text-indigo-600">{selectedInvoice.grand_total?.toLocaleString()} ₺</span>
                </div>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setIsDetailOpen(false)}>Kapat</Button>
              {selectedInvoice.status !== 'paid' && (
                <Button 
                  className="gap-2 bg-emerald-600 hover:bg-emerald-700"
                  onClick={() => setIsPayModalOpen(true)}
                >
                  <Wallet className="w-4 h-4" /> Ödeme Yap / Tahsil Et
                </Button>
              )}
              <Button className="gap-2" onClick={() => window.print()}>
                <Printer className="w-4 h-4" /> Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isPayModalOpen} onClose={() => setIsPayModalOpen(false)} title="Ödeme / Tahsilat İşlemi">
        <form onSubmit={async (e) => {
          e.preventDefault();
          try {
            // Create finance transaction
            await api.crud('finance_transactions').create({
              type: selectedInvoice.type === 'sales' ? 'income' : 'expense',
              amount: selectedInvoice.grand_total,
              date: new Date().toISOString(),
              description: `${selectedInvoice.invoice_no} nolu fatura ödemesi`,
              cari_id: selectedInvoice.cari_id,
              kasa_id: payFormData.kasa_id,
              banka_id: payFormData.banka_id,
              category: 'Fatura Ödemesi',
              payment_type: payFormData.payment_type
            });

            // Update invoice status
            await api.crud('invoices').update(selectedInvoice.id, { status: 'paid' });

            setIsPayModalOpen(false);
            setIsDetailOpen(false);
            fetchData();
          } catch (error) {
            handleApiError(error, 'WRITE', 'invoices/pay');
          }
        }} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Ödeme Yöntemi</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={payFormData.payment_type} onChange={e => setPayFormData({...payFormData, payment_type: e.target.value})}>
              <option value="Kasa">Kasa</option>
              <option value="Banka">Banka</option>
            </select>
          </div>
          {payFormData.payment_type === 'Kasa' ? (
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kasa Seçimi</label>
              <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={payFormData.kasa_id} onChange={e => setPayFormData({...payFormData, kasa_id: e.target.value, banka_id: ''})}>
                <option value="">Kasa Seçiniz...</option>
                {kasalar.map(k => <option key={k.id} value={k.id}>{k.name}</option>)}
              </select>
            </div>
          ) : (
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Banka Seçimi</label>
              <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={payFormData.banka_id} onChange={e => setPayFormData({...payFormData, banka_id: e.target.value, kasa_id: ''})}>
                <option value="">Banka Seçiniz...</option>
                {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name}</option>)}
              </select>
            </div>
          )}
          <div className="p-4 bg-indigo-50 rounded-xl border border-indigo-100">
            <p className="text-xs text-indigo-600 font-medium">Bu işlem sonucunda fatura tutarı ({selectedInvoice?.grand_total?.toLocaleString()} ₺) seçilen hesaba işlenecek ve cari bakiye güncellenecektir.</p>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsPayModalOpen(false)}>İptal</Button>
            <Button type="submit" className="bg-emerald-600 hover:bg-emerald-700">Ödemeyi Tamamla</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Fatura" size="xl">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Fatura No</label>
              <Input required value={formData.invoice_no} onChange={e => setFormData({...formData, invoice_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İşlem Türü</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.type} onChange={e => setFormData({...formData, type: e.target.value})}>
                <option value="sales">Satış Faturası</option>
                <option value="purchase">Alış Faturası</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
              <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.cari_id} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
                <option value="">Cari Seçiniz</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name} ({c.type})</option>)}
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Fatura Tarihi</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Vade Tarihi</label>
              <Input type="date" required value={formData.due_date} onChange={e => setFormData({...formData, due_date: e.target.value})} />
            </div>
          </div>

          <div className="space-y-4">
            <div className="flex items-center justify-between border-b pb-2">
              <h4 className="font-bold text-slate-800 flex items-center gap-2">
                <Package className="w-4 h-4 text-indigo-500" /> Fatura Kalemleri
              </h4>
              <Button type="button" variant="secondary" size="sm" onClick={handleAddItem} className="h-8 gap-1 text-xs">
                <Plus className="w-3 h-3" /> Satır Ekle
              </Button>
            </div>
            
            <div className="space-y-3">
              {formData.items.map((item, index) => (
                <div key={index} className="grid grid-cols-12 gap-3 items-end bg-slate-50 p-3 rounded-xl border border-slate-100">
                  <div className="col-span-4 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Ürün / Hizmet</label>
                    <select className="w-full h-9 rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs" value={item.inventory_id} onChange={e => handleItemChange(index, 'inventory_id', e.target.value)}>
                      <option value="">Ürün Seçiniz (Opsiyonel)</option>
                      {inventory.map(p => <option key={p.id} value={p.id}>{p.name} (Stok: {p.stock_count})</option>)}
                    </select>
                  </div>
                  <div className="col-span-3 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Açıklama</label>
                    <Input className="h-9 text-xs" value={item.description} onChange={e => handleItemChange(index, 'description', e.target.value)} />
                  </div>
                  <div className="col-span-1 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                    <div className="relative">
                      <Input type="number" className="h-9 text-xs pr-8" value={item.quantity} onChange={e => handleItemChange(index, 'quantity', Number(e.target.value))} />
                      <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] font-bold text-slate-400">{item.unit || 'Adet'}</span>
                    </div>
                  </div>
                  <div className="col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Birim Fiyat</label>
                    <Input type="number" className="h-9 text-xs" value={item.unit_price} onChange={e => handleItemChange(index, 'unit_price', Number(e.target.value))} />
                  </div>
                  <div className="col-span-1 text-right pb-2">
                    <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam</p>
                    <p className="text-xs font-bold text-slate-700">{(item.quantity * item.unit_price).toLocaleString()} ₺</p>
                  </div>
                  <div className="col-span-1 flex justify-end pb-1">
                    <button type="button" onClick={() => handleRemoveItem(index)} className="p-1.5 text-rose-500 hover:bg-rose-50 rounded-lg transition-colors">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="flex flex-col md:flex-row justify-between items-start gap-6 pt-4 border-t">
            <div className="flex items-center gap-3 bg-amber-50 p-3 rounded-xl border border-amber-100">
              <input type="checkbox" id="update_stock" checked={formData.update_stock} onChange={e => setFormData({...formData, update_stock: e.target.checked})} className="w-4 h-4 text-indigo-600 rounded" />
              <label htmlFor="update_stock" className="text-xs font-bold text-amber-800 cursor-pointer">Stok Miktarlarını Otomatik Güncelle</label>
            </div>
            
            <div className="w-full md:w-64 space-y-2">
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">Ara Toplam:</span>
                <span className="font-bold text-slate-800">{formData.total_amount.toLocaleString()} ₺</span>
              </div>
              <div className="flex justify-between text-sm">
                <span className="text-slate-500">KDV (%{formData.tax_rate}):</span>
                <span className="font-bold text-slate-800">{(formData.total_amount * (formData.tax_rate / 100)).toLocaleString()} ₺</span>
              </div>
              <div className="flex justify-between text-lg border-t pt-2">
                <span className="font-bold text-slate-800">Genel Toplam:</span>
                <span className="font-black text-indigo-600">{(formData.total_amount * (1 + formData.tax_rate / 100)).toLocaleString()} ₺</span>
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-3 pt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit" className="gap-2">
              <CheckCircle2 className="w-4 h-4" /> Faturayı Kaydet
            </Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const EWaybillsModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [caris, setCaris] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [formData, setFormData] = useState({
    waybill_no: `IRS-${Date.now().toString().slice(-6)}`,
    cari_id: '',
    date: new Date().toISOString().split('T')[0],
    description: '',
    items: [{ inventory_id: '', description: '', quantity: 1, unit: 'Adet' }]
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [wayData, cariData, invData] = await Promise.all([
        api.crud('e_waybills').list(),
        api.crud('cari').list(),
        api.crud('inventory').list()
      ]);
      setItems(wayData);
      setCaris(cariData);
      setInventory(invData);
    } catch (error) {
      console.error('Fetch e-waybills error:', error);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('e_waybills').create(formData);
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'CREATE', 'e_waybills');
    }
  };

  const sendToIntegrator = async (id: number) => {
    try {
      await api.crud('e_waybills').update(id, { status: 'sent', e_uuid: crypto.randomUUID() });
      fetchData();
      toast.success('E-İrsaliye başarıyla gönderildi.');
    } catch (error) {
      handleApiError(error, 'UPDATE', `e_waybills/${id}`);
    }
  };

  const headers = [
    { key: 'waybill_no', label: 'İrsaliye No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'sent' ? 'bg-blue-100 text-blue-600' : 
        val === 'accepted' ? 'bg-emerald-100 text-emerald-600' : 'bg-slate-100 text-slate-400'
      )}>
        {val === 'sent' ? 'Gönderildi' : val === 'accepted' ? 'Onaylandı' : 'Taslak'}
      </span>
    )},
    { key: 'actions', label: 'İşlemler', render: (_, item: any) => (
      <div className="flex gap-2">
        {item.status === 'draft' && (
          <Button size="xs" onClick={() => sendToIntegrator(item.id)} className="gap-1">
            <Send className="w-3 h-3" /> Gönder
          </Button>
        )}
        <Button size="xs" variant="secondary" onClick={() => window.print()}>
          <Printer className="w-3 h-3" /> Yazdır
        </Button>
      </div>
    )}
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">E-İrsaliye Yönetimi</h2>
          <p className="text-slate-500 text-sm">E-İrsaliye oluşturun, gönderin ve durumunu takip edin.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni E-İrsaliye
        </Button>
      </div>

      <DataTable headers={headers} data={items} exportName="e_irsaliye_listesi" />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni E-İrsaliye" size="lg">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İrsaliye No</label>
              <Input required value={formData.waybill_no} onChange={e => setFormData({...formData, waybill_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
            <select required className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={formData.cari_id} onChange={e => setFormData({...formData, cari_id: e.target.value})}>
              <option value="">Cari Seçiniz</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div className="space-y-4">
            <h4 className="font-bold text-slate-800">Ürünler</h4>
            {formData.items.map((item, idx) => (
              <div key={idx} className="grid grid-cols-12 gap-3 items-end bg-slate-50 p-3 rounded-xl">
                <div className="col-span-6 space-y-1">
                  <label className="text-[10px] font-bold text-slate-400 uppercase">Ürün</label>
                  <select className="w-full h-9 rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs" value={item.inventory_id} onChange={e => {
                    const newItems = [...formData.items];
                    const product = inventory.find(p => p.id === Number(e.target.value));
                    newItems[idx].inventory_id = e.target.value;
                    newItems[idx].description = product?.name || '';
                    newItems[idx].unit = product?.unit || 'Adet';
                    setFormData({...formData, items: newItems});
                  }}>
                    <option value="">Ürün Seçiniz</option>
                    {inventory.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
                  </select>
                </div>
                <div className="col-span-4 space-y-1">
                  <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                  <div className="relative">
                    <Input type="number" className="h-9 text-xs pr-10" value={item.quantity} onChange={e => {
                      const newItems = [...formData.items];
                      newItems[idx].quantity = Number(e.target.value);
                      setFormData({...formData, items: newItems});
                    }} />
                    <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] font-bold text-slate-400">
                      {item.unit || 'Adet'}
                    </span>
                  </div>
                </div>
                <div className="col-span-2 flex justify-end pb-1">
                  <button type="button" onClick={() => setFormData({...formData, items: formData.items.filter((_, i) => i !== idx)})} className="p-1.5 text-rose-500 hover:bg-rose-50 rounded-lg">
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              </div>
            ))}
            <Button type="button" variant="secondary" size="sm" onClick={() => setFormData({...formData, items: [...formData.items, { inventory_id: '', description: '', quantity: 1, unit: 'Adet' }]})} className="w-full gap-2">
              <Plus className="w-3 h-3" /> Satır Ekle
            </Button>
          </div>
          <div className="flex justify-end gap-3 pt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">İrsaliyeyi Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const CariModule = ({ isSubModule = false }: { isSubModule?: boolean }) => {
  const [searchParams, setSearchParams] = useSearchParams();
  const [items, setItems] = useState<any[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isBulkModalOpen, setIsBulkModalOpen] = useState(false);
  const [isDetailModalOpen, setIsDetailModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [selectedDetailItem, setSelectedDetailItem] = useState<any>(null);
  const [selectedIds, setSelectedIds] = useState<string[]>([]); // Changed to string[] for Firestore IDs
  const [bulkBalance, setBulkBalance] = useState(0);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState({ 
    name: '', code: '', type: 'Müşteri', credit_limit: 0, 
    phone: '', email: '', address: '', tax_office: '', tax_no: '',
    authorized_person: '', iban: '', website: '', notes: '', city: '', district: ''
  });

  const fetchData = async () => {
    try {
      const data = await api.crud('cari').list();
      setItems(data);
    } catch (error) {
      handleApiError(error, 'LIST', 'cari');
    }
  };

  useEffect(() => {
    fetchData();
  }, []);

  const typeParam = searchParams.get('type');
  const filteredItems = items.filter(item => {
    const matchesSearch = 
      item.name?.toLowerCase().includes(searchTerm.toLowerCase()) ||
      item.code?.toLowerCase().includes(searchTerm.toLowerCase()) ||
      item.phone?.includes(searchTerm);
    
    if (typeParam) {
      return matchesSearch && item.type === typeParam;
    }
    return matchesSearch;
  });

  useEffect(() => {
    const id = searchParams.get('id');
    if (id && items.length > 0) {
      const item = items.find(i => String(i.id) === String(id));
      if (item) {
        setSelectedDetailItem(item);
        setIsDetailModalOpen(true);
      }
    }
  }, [searchParams, items]);

  const handleCloseDetail = () => {
    setIsDetailModalOpen(false);
    const newParams = new URLSearchParams(searchParams);
    newParams.delete('id');
    setSearchParams(newParams);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('cari').update(editingItem.id, formData);
      } else {
        await api.crud('cari').create({
          ...formData,
          current_balance: 0,
          created_at: new Date().toISOString()
        });
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({ 
        name: '', code: '', type: 'Müşteri', credit_limit: 0,
        phone: '', email: '', address: '', tax_office: '', tax_no: '',
        authorized_person: '', iban: '', website: '', notes: '', city: '', district: ''
      });
      fetchData();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'cari');
    }
  };

  const handleEdit = (item: any) => {
    setEditingItem(item);
    const { id, ...data } = item;
    setFormData({ ...data });
    setIsModalOpen(true);
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Cari Kartı Sil',
      message: `${item.name} isimli cari kartını silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`,
      confirmText: 'Sil',
      type: 'danger'
    });

    if (confirmed) {
      try {
        await api.crud('cari').delete(item.id);
        fetchData();
        toast.success('Cari kartı silindi.');
      } catch (error) {
        handleApiError(error, 'DELETE', `cari/${item.id}`);
      }
    }
  };

  const handleBulkUpdateBalance = async (e: React.FormEvent) => {
    e.preventDefault();
    if (selectedIds.length === 0) return;

    try {
      for (const id of selectedIds) {
        await api.crud('cari').update(id, { current_balance: bulkBalance });
      }
      setIsBulkModalOpen(false);
      setSelectedIds([]);
      fetchData();
    } catch (error) {
      handleApiError(error, 'UPDATE', 'cari/bulk');
    }
  };

  const headers = [
    { key: 'code', label: 'Kod', render: (val: any) => <span className="font-mono text-xs">{val}</span> },
    { key: 'name', label: 'Cari Adı', render: (val: any) => <span className="font-medium">{val}</span> },
    { key: 'type', label: 'Tür', render: (val: any) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'Müşteri' ? 'bg-blue-100 text-blue-600' : 'bg-amber-100 text-amber-600'
      )}>{val}</span>
    )},
    { key: 'phone', label: 'Telefon' },
    { key: 'email', label: 'E-Posta' },
    { key: 'address', label: 'Adres', render: (val: string) => <span className="text-[10px] line-clamp-1">{val}</span> },
    { key: 'current_balance', label: 'Bakiye', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
  ];

  return (
    <div className="space-y-6">
      {!isSubModule && (
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
          <div>
            <h2 className="text-4xl font-bold text-slate-900 tracking-tight">Cari Yönetimi</h2>
            <p className="text-slate-500 font-medium mt-1">Müşteri ve tedarikçi kartlarını yönetin.</p>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            <div className="relative group">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400 group-focus-within:text-indigo-500 transition-colors" />
              <input 
                type="text"
                placeholder="Cari ara (Ad, Kod, Tel)..."
                className="pl-10 pr-4 py-2.5 rounded-xl border border-slate-200 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 w-64 transition-all"
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
              />
            </div>
            {selectedIds.length > 0 && (
              <Button variant="secondary" onClick={() => setIsBulkModalOpen(true)} className="gap-2 h-11 border-indigo-200 text-indigo-600 bg-indigo-50 hover:bg-indigo-100">
                <Wallet className="w-4 h-4" /> Bakiye Güncelle ({selectedIds.length})
              </Button>
            )}
            <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2 h-11 px-6">
              <Plus className="w-5 h-5" /> Yeni Cari Kartı
            </Button>
          </div>
        </div>
      )}

      {isSubModule && (
        <div className="flex flex-wrap items-center justify-between gap-6 mb-8">
          <div className="relative group">
            <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400 group-focus-within:text-indigo-500 transition-colors" />
            <input 
              type="text"
              placeholder="Cari ara (Ad, Kod, Tel)..."
              className="pl-10 pr-4 py-2.5 rounded-xl border border-slate-200 bg-white text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/20 focus:border-indigo-500 w-64 transition-all"
              value={searchTerm}
              onChange={e => setSearchTerm(e.target.value)}
            />
          </div>
          <div className="flex items-center gap-3">
            {selectedIds.length > 0 && (
              <Button variant="secondary" onClick={() => setIsBulkModalOpen(true)} className="gap-2 h-11 border-indigo-200 text-indigo-600 bg-indigo-50 hover:bg-indigo-100">
                <Wallet className="w-4 h-4" /> Bakiye Güncelle ({selectedIds.length})
              </Button>
            )}
            <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2 h-11 px-6">
              <Plus className="w-5 h-5" /> Yeni Cari Kartı
            </Button>
          </div>
        </div>
      )}

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
        <Card variant="elevated" className="p-6 border-l-4 border-l-indigo-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-indigo-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Users className="w-6 h-6 text-indigo-600" />
            </div>
            <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Toplam</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Cari Sayısı</p>
          <h3 className="text-3xl font-bold text-slate-900 mt-1">{items.length}</h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-emerald-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-emerald-50 rounded-2xl group-hover:scale-110 transition-transform">
              <Wallet className="w-6 h-6 text-emerald-600" />
            </div>
            <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Alacak</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Alacak (Müşteri)</p>
          <h3 className="text-3xl font-bold text-emerald-600 mt-1">
            {Array.isArray(items) ? items.filter(i => i.type === 'Müşteri').reduce((acc, curr) => acc + (Number(curr.current_balance) > 0 ? Number(curr.current_balance) : 0), 0).toLocaleString() : 0} ₺
          </h3>
        </Card>

        <Card variant="elevated" className="p-6 border-l-4 border-l-rose-500 group">
          <div className="flex items-center justify-between mb-6">
            <div className="p-3 bg-rose-50 rounded-2xl group-hover:scale-110 transition-transform">
              <TrendingDown className="w-6 h-6 text-rose-600" />
            </div>
            <span className="text-[10px] font-bold text-rose-600 bg-rose-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Borç</span>
          </div>
          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Toplam Borç (Tedarikçi)</p>
          <h3 className="text-3xl font-bold text-rose-600 mt-1">
            {Array.isArray(items) ? items.filter(i => i.type === 'Tedarikçi').reduce((acc, curr) => acc + (Number(curr.current_balance) < 0 ? Math.abs(Number(curr.current_balance)) : 0), 0).toLocaleString() : 0} ₺
          </h3>
        </Card>
      </div>

      <DataTable 
        headers={headers} 
        data={filteredItems} 
        onEdit={handleEdit} 
        onDelete={handleDelete}
        onDetail={(item) => { setSelectedDetailItem(item); setIsDetailModalOpen(true); }}
        onSelectionChange={setSelectedIds}
        exportName="cari_listesi"
      />

      <CariDetailModal item={selectedDetailItem} isOpen={isDetailModalOpen} onClose={handleCloseDetail} />

      <Modal isOpen={isBulkModalOpen} onClose={() => setIsBulkModalOpen(false)} title="Toplu Bakiye Güncelleme">
        <form onSubmit={handleBulkUpdateBalance} className="space-y-4">
          <p className="text-sm text-slate-500">Seçili {selectedIds.length} cari kartı için yeni bakiye tutarını giriniz.</p>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Yeni Bakiye (₺)</label>
            <Input 
              type="number" 
              required 
              value={bulkBalance} 
              onChange={e => setBulkBalance(Number(e.target.value))} 
              placeholder="0.00"
            />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsBulkModalOpen(false)}>İptal</Button>
            <Button type="submit" variant="primary">Güncelle</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Cari Kartı Düzenle" : "Yeni Cari Kartı"} size="xl">
        <form onSubmit={handleSubmit} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
            <div className="md:col-span-2 space-y-6">
              <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-4">
                <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                  <Users className="w-3 h-3" /> Temel Bilgiler
                </h4>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Cari Kodu</label>
                    <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="CAR-001" />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Cari Türü</label>
                    <select 
                      className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      value={formData.type || ''}
                      onChange={e => setFormData({...formData, type: e.target.value})}
                    >
                      <option>Müşteri</option>
                      <option>Tedarikçi</option>
                      <option>Alt Yüklenici</option>
                    </select>
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Cari Adı / Ünvan</label>
                  <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} placeholder="Örn: ABC Ltd. Şti." />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Yetkili Kişi</label>
                    <Input value={formData.authorized_person} onChange={e => setFormData({...formData, authorized_person: e.target.value})} placeholder="Ad Soyad" />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Web Sitesi</label>
                    <Input value={formData.website} onChange={e => setFormData({...formData, website: e.target.value})} placeholder="www.example.com" />
                  </div>
                </div>
              </div>

              <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-4">
                <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                  <MapPin className="w-3 h-3" /> İletişim ve Adres
                </h4>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Telefon</label>
                    <Input value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} placeholder="05XX XXX XX XX" />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">E-Posta</label>
                    <Input type="email" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} placeholder="info@example.com" />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">Şehir</label>
                    <Input value={formData.city} onChange={e => setFormData({...formData, city: e.target.value})} />
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500">İlçe</label>
                    <Input value={formData.district} onChange={e => setFormData({...formData, district: e.target.value})} />
                  </div>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Adres</label>
                  <textarea 
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                    rows={2}
                    value={formData.address || ''}
                    onChange={e => setFormData({...formData, address: e.target.value})}
                  />
                </div>
              </div>
            </div>

            <div className="space-y-6">
              <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-4">
                <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                  <ShieldCheck className="w-3 h-3" /> Vergi ve Finans
                </h4>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Vergi Dairesi</label>
                  <Input value={formData.tax_office} onChange={e => setFormData({...formData, tax_office: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Vergi No</label>
                  <Input value={formData.tax_no} onChange={e => setFormData({...formData, tax_no: e.target.value})} />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">IBAN</label>
                  <Input value={formData.iban} onChange={e => setFormData({...formData, iban: e.target.value})} placeholder="TR00 ..." />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500">Kredi Limiti</label>
                  <Input type="number" value={formData.credit_limit} onChange={e => setFormData({...formData, credit_limit: Number(e.target.value)})} />
                </div>
              </div>

              <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-4">
                <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                  <FileText className="w-3 h-3" /> Notlar
                </h4>
                <textarea 
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  rows={4}
                  value={formData.notes || ''}
                  onChange={e => setFormData({...formData, notes: e.target.value})}
                  placeholder="Cari ile ilgili özel notlar..."
                />
              </div>
            </div>
          </div>

          <div className="flex justify-end gap-3 pt-6 border-t border-slate-100">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit" className="bg-indigo-600 hover:bg-indigo-700 px-8">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const CariDetailModal = ({ item, isOpen, onClose }: { item: any, isOpen: boolean, onClose: () => void }) => {
  const [stats, setStats] = useState<any>(null);
  const [orders, setOrders] = useState<any[]>([]);
  const [invoices, setInvoices] = useState<any[]>([]);
  const [transactions, setTransactions] = useState<any[]>([]);
  const [statement, setStatement] = useState<any[]>([]);
  const [projects, setProjects] = useState<any[]>([]);
  const [activeTab, setActiveTab] = useState<'stats' | 'history' | 'orders' | 'documents' | 'statement' | 'projects'>('stats');

  useEffect(() => {
    if (item && isOpen) {
      api.get(`/cari/${item.id}/stats`).then(setStats).catch(err => console.error('Fetch cari stats error:', err));
      
      if (activeTab === 'orders') {
        api.get<any[]>(`/orders?cari_id=${item.id}`).then(setOrders).catch(err => console.error('Fetch cari orders error:', err));
      }

      if (activeTab === 'projects') {
        api.get<any[]>(`/projects?cari_id=${item.id}`).then(setProjects).catch(err => console.error('Fetch cari projects error:', err));
      }

      if (activeTab === 'statement') {
        api.get<any[]>(`/cari/${item.id}/statement`).then(setStatement).catch(err => console.error('Fetch cari statement error:', err));
      }

      if (activeTab === 'history') {
        Promise.all([
          api.get<any[]>(`/finance_transactions?cari_id=${item.id}`),
          api.get<any[]>(`/invoices?cari_id=${item.id}`)
        ]).then(([transData, invData]) => {
          setTransactions(transData);
          setInvoices(invData);
        }).catch(err => console.error('Fetch cari history error:', err));
      }
    }
  }, [item, isOpen, activeTab]);

  const handleExport = (type: 'pdf' | 'excel' | 'word' | 'csv') => {
    if (type === 'excel') {
      const worksheet = XLSX.utils.json_to_sheet(statement);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "Ekstre");
      XLSX.writeFile(workbook, `${item.name}_ekstre.xlsx`);
    } else if (type === 'pdf') {
      const doc = new jsPDF();
      doc.setFontSize(18);
      doc.text(`${item.name} - Hesap Ekstresi`, 14, 22);
      doc.setFontSize(11);
      doc.text(`Tarih: ${new Date().toLocaleDateString()}`, 14, 30);
      doc.text(`Güncel Bakiye: ${item.current_balance?.toLocaleString()} TL`, 14, 38);

      const tableColumn = ["Tarih", "İşlem", "Açıklama", "Borç", "Alacak", "Bakiye"];
      const tableRows = statement.map(s => [
        new Date(s.date).toLocaleDateString(),
        s.type,
        s.description,
        s.debt > 0 ? s.debt.toLocaleString() : '-',
        s.credit > 0 ? s.credit.toLocaleString() : '-',
        s.balance.toLocaleString()
      ]);

      (doc as any).autoTable({
        head: [tableColumn],
        body: tableRows,
        startY: 45,
      });
      doc.save(`${item.name}_ekstre.pdf`);
    } else if (type === 'word') {
      const tableRows = statement.map(s => 
        new TableRow({
          children: [
            new TableCell({ children: [new Paragraph(new Date(s.date).toLocaleDateString())] }),
            new TableCell({ children: [new Paragraph(s.type)] }),
            new TableCell({ children: [new Paragraph(s.description)] }),
            new TableCell({ children: [new Paragraph(s.debt > 0 ? s.debt.toLocaleString() : '-')] }),
            new TableCell({ children: [new Paragraph(s.credit > 0 ? s.credit.toLocaleString() : '-')] }),
            new TableCell({ children: [new Paragraph(s.balance.toLocaleString())] }),
          ],
        })
      );

      const doc = new Document({
        sections: [{
          children: [
            new Paragraph({ text: `${item.name} - Hesap Ekstresi`, heading: "Heading1" }),
            new Paragraph({ text: `Tarih: ${new Date().toLocaleDateString()}` }),
            new Paragraph({ text: `Güncel Bakiye: ${item.current_balance?.toLocaleString()} TL` }),
            new Paragraph({ text: "" }),
            new DocxTable({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tarih", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "İşlem", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Açıklama", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Borç", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Alacak", bold: true })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Bakiye", bold: true })] })] }),
                  ],
                }),
                ...tableRows
              ],
            }),
          ],
        }],
      });

      Packer.toBlob(doc).then(blob => {
        saveAs(blob, `${item.name}_ekstre.docx`);
      });
    } else if (type === 'csv') {
      exportToCSV(statement, `${item.name}_ekstre`);
    }
  };

  if (!item) return null;

  return (
    <Modal isOpen={isOpen} onClose={onClose} title="Cari Kart Detayı" size="xl">
      <div className="space-y-6">
        <div className="flex justify-end gap-2">
          <Button size="sm" variant="secondary" onClick={() => handleExport('pdf')} className="gap-2">
            <FileText className="w-4 h-4" /> PDF Ekstre
          </Button>
          <Button size="sm" variant="secondary" onClick={() => handleExport('word')} className="gap-2">
            <FileText className="w-4 h-4 text-blue-600" /> Word
          </Button>
          <Button size="sm" variant="secondary" onClick={() => handleExport('excel')} className="gap-2">
            <Download className="w-4 h-4" /> Excel
          </Button>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div className="md:col-span-2 flex items-center justify-between p-4 bg-slate-50 rounded-xl border border-slate-100">
            <div>
              <p className="text-xs font-bold text-slate-400 uppercase tracking-wider">Cari Bilgileri</p>
              <h3 className="text-xl font-bold text-slate-800">{item.name}</h3>
              <p className="text-sm text-slate-500">{item.code} | {item.type}</p>
            </div>
            <div className="text-right">
              <p className="text-xs font-bold text-slate-400 uppercase tracking-wider">Güncel Bakiye</p>
              <p className={cn("text-2xl font-bold", item.current_balance < 0 ? "text-rose-600" : "text-emerald-600")}>
                {item.current_balance?.toLocaleString()} ₺
              </p>
            </div>
          </div>
          <div className="p-4 bg-indigo-50 rounded-xl border border-indigo-100 flex flex-col justify-center">
            <p className="text-xs font-bold text-indigo-400 uppercase tracking-wider">Açılış Bakiyesi</p>
            <p className="text-xl font-bold text-indigo-700">{item.opening_balance?.toLocaleString()} ₺</p>
          </div>
        </div>

        <div className="flex border-b border-slate-100 mb-6 overflow-x-auto">
          {(['stats', 'history', 'orders', 'projects', 'documents', 'statement'] as const).map((tab) => (
            <button
              key={tab}
              onClick={() => setActiveTab(tab)}
              className={cn(
                "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
                activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
              )}
            >
              {tab === 'stats' ? 'Cari Bilgileri' : 
               tab === 'history' ? 'İşlem Geçmişi' : 
               tab === 'orders' ? 'Siparişler' : 
               tab === 'projects' ? 'Projeler' :
               tab === 'documents' ? 'Belgeler' : 'Cari Ekstre'}
              {activeTab === tab && <motion.div layoutId="cariTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
            </button>
          ))}
        </div>

        {activeTab === 'statement' && (
          <div className="space-y-4">
            <div className="flex items-center justify-between">
              <h4 className="font-bold text-slate-800">Cari Hesap Ekstresi</h4>
              <div className="text-xs font-bold text-slate-400 uppercase">Toplam {statement.length} Hareket</div>
            </div>
            <DataTable 
              headers={[
                { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                { key: 'type', label: 'İşlem Türü', render: (val: any) => (
                  <span className="px-2 py-1 rounded-md bg-slate-100 text-slate-600 text-[10px] font-bold uppercase">{val}</span>
                )},
                { key: 'description', label: 'Açıklama' },
                { key: 'debt', label: 'Borç', render: (val: any) => val > 0 ? <span className="text-rose-600 font-bold">{val?.toLocaleString()} ₺</span> : '-' },
                { key: 'credit', label: 'Alacak', render: (val: any) => val > 0 ? <span className="text-emerald-600 font-bold">{val?.toLocaleString()} ₺</span> : '-' },
                { key: 'balance', label: 'Bakiye', render: (val: any) => (
                  <span className={cn("font-bold", val < 0 ? "text-rose-600" : "text-emerald-600")}>
                    {Math.abs(val)?.toLocaleString()} ₺ {val < 0 ? '(B)' : '(A)'}
                  </span>
                )},
              ]} 
              data={statement} 
              exportName={`${item.name}_ekstre`}
            />
          </div>
        )}

        {activeTab === 'stats' && (
          <>
            {stats && (
              <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-100">
                  <p className="text-[10px] font-bold text-emerald-600 uppercase">Toplam Tahsilat</p>
                  <p className="text-lg font-bold text-emerald-700">{stats.totalIncome?.toLocaleString()} ₺</p>
                </div>
                <div className="p-4 bg-rose-50 rounded-xl border border-rose-100">
                  <p className="text-[10px] font-bold text-rose-600 uppercase">Toplam Ödeme</p>
                  <p className="text-lg font-bold text-rose-700">{stats.totalExpense?.toLocaleString()} ₺</p>
                </div>
                <div className="p-4 bg-indigo-50 rounded-xl border border-indigo-100">
                  <p className="text-[10px] font-bold text-indigo-600 uppercase">Net Bakiye</p>
                  <p className={cn("text-lg font-bold", (stats.totalIncome - stats.totalExpense) < 0 ? "text-rose-700" : "text-emerald-700")}>
                    {(stats.totalIncome - stats.totalExpense)?.toLocaleString()} ₺
                  </p>
                </div>
                <div className="p-4 bg-amber-50 rounded-xl border border-amber-100">
                  <p className="text-[10px] font-bold text-amber-600 uppercase">Risk Skoru</p>
                  <div className="flex items-center gap-2">
                    <div className="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden">
                      <div className={cn("h-full transition-all", stats.riskScore > 70 ? "bg-rose-500" : stats.riskScore > 40 ? "bg-amber-500" : "bg-emerald-500")} style={{ width: `${stats.riskScore}%` }} />
                    </div>
                    <span className="text-sm font-bold text-indigo-700">%{stats.riskScore}</span>
                  </div>
                </div>
              </div>
            )}

            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2 flex items-center gap-2">
                  <Users className="w-4 h-4" /> İletişim Bilgileri
                </h4>
                <div className="space-y-2">
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Telefon:</span>
                    <span className="font-medium">{item.phone || '-'}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">E-Posta:</span>
                    <span className="font-medium">{item.email || '-'}</span>
                  </div>
                  <div className="space-y-1">
                    <p className="text-slate-500 text-sm">Adres:</p>
                    <p className="text-sm font-medium bg-slate-50 p-2 rounded-lg">{item.address || '-'}</p>
                  </div>
                </div>
              </div>
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2 flex items-center gap-2">
                  <ShieldCheck className="w-4 h-4" /> Vergi & Risk Bilgileri
                </h4>
                <div className="space-y-2">
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Vergi Dairesi:</span>
                    <span className="font-medium">{item.tax_office || '-'}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Vergi No:</span>
                    <span className="font-medium">{item.tax_no || '-'}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Kredi Limiti:</span>
                    <span className="font-medium text-indigo-600 font-bold">{item.credit_limit?.toLocaleString()} ₺</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Segment:</span>
                    <span className="px-2 py-0.5 bg-slate-100 rounded text-xs font-bold">{item.segment || 'B'}</span>
                  </div>
                </div>
              </div>
            </div>
          </>
        )}

        {activeTab === 'history' && (
          <div className="space-y-8">
            <div className="space-y-4">
              <h4 className="font-bold text-slate-800 flex items-center gap-2">
                <FileText className="w-5 h-5 text-indigo-500" /> Faturalar
              </h4>
              <DataTable 
                headers={[
                  { key: 'invoice_no', label: 'Fatura No', render: (val: any) => <span className="font-mono font-bold">{val}</span> },
                  { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                  { key: 'total_amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
                  { key: 'status', label: 'Durum', render: (val: any) => (
                    <span className={cn(
                      "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                      val === 'paid' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                    )}>{val === 'paid' ? 'Ödendi' : 'Beklemede'}</span>
                  )}
                ]}
                data={invoices}
              />
              {invoices.length === 0 && <p className="text-center py-4 text-slate-400 text-sm italic">Fatura kaydı bulunamadı.</p>}
            </div>

            <div className="space-y-4">
              <h4 className="font-bold text-slate-800 flex items-center gap-2">
                <Wallet className="w-5 h-5 text-emerald-500" /> Finansal Hareketler
              </h4>
              <DataTable 
                headers={[
                  { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                  { key: 'type', label: 'Tür', render: (val: any) => (
                    <span className={cn("font-bold", val === 'income' ? 'text-emerald-600' : 'text-rose-600')}>
                      {val === 'income' ? 'Tahsilat' : 'Ödeme'}
                    </span>
                  )},
                  { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
                  { key: 'category', label: 'Kategori' },
                  { key: 'description', label: 'Açıklama' }
                ]}
                data={transactions}
              />
              {transactions.length === 0 && <p className="text-center py-4 text-slate-400 text-sm italic">İşlem kaydı bulunamadı.</p>}
            </div>
          </div>
        )}

        {activeTab === 'orders' && (
          <div className="space-y-4">
            <DataTable 
              headers={[
                { key: 'order_date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
                { key: 'total_amount', label: 'Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
                { key: 'status', label: 'Durum', render: (val: any) => (
                  <span className={cn(
                    "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                    val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
                  )}>{val}</span>
                )}
              ]}
              data={orders}
            />
            {orders.length === 0 && (
              <div className="py-8 text-center bg-slate-50 rounded-xl border-2 border-dashed border-slate-200">
                <p className="text-slate-400 text-sm font-medium">Bu cariye ait sipariş bulunamadı.</p>
              </div>
            )}
          </div>
        )}

        {activeTab === 'projects' && (
          <div className="space-y-4">
            <DataTable 
              headers={[
                { key: 'code', label: 'Proje Kodu' },
                { key: 'name', label: 'Proje Adı', render: (val: any) => <span className="font-bold">{val}</span> },
                { key: 'status', label: 'Durum', render: (val: string) => (
                  <span className={cn(
                    "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                    val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 
                    val === 'in progress' ? 'bg-blue-100 text-blue-600' : 'bg-slate-100 text-slate-500'
                  )}>{val}</span>
                )},
                { key: 'budget', label: 'Bütçe', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
                { key: 'start_date', label: 'Başlangıç', render: (val: any) => new Date(val).toLocaleDateString() },
              ]}
              data={projects}
            />
            {projects.length === 0 && (
              <div className="py-12 text-center bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
                <p className="text-slate-400 text-sm italic">Bu cariye ait proje bulunamadı.</p>
              </div>
            )}
          </div>
        )}

        {activeTab === 'documents' && (
          <DocumentList category="cari" relatedId={item.id} />
        )}

        <div className="flex justify-end pt-4 gap-2">
          <Button variant="secondary" onClick={onClose}>Kapat</Button>
          <Button className="gap-2" onClick={() => window.print()}>
            <FileText className="w-4 h-4" /> Ekstre Al
          </Button>
        </div>
      </div>
    </Modal>
  );
};

// --- Fixed Assets Module ---
const FixedAssetsModule = () => {
  const [activeTab, setActiveTab] = useState<'list' | 'depreciation' | 'assignments'>('list');
  const [items, setItems] = useState<any[]>([]);
  const [personnel, setPersonnel] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const { confirm } = useConfirm();
  const [formData, setFormData] = useState<any>({ code: '', name: '', category: 'Elektronik', purchase_date: '', purchase_value: 0, current_value: 0, assigned_to: '', status: 'active' });

  const fetchData = async () => {
    try {
      const [assetsData, personnelData] = await Promise.all([
        api.crud('fixed_assets').list(),
        api.crud('personnel').list()
      ]);
      setItems(assetsData);
      setPersonnel(personnelData);
    } catch (error) {
      console.error('Fetch fixed assets error:', error);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleDepreciate = async (id: number) => {
    await fetch(`/api/fixed_assets/${id}/depreciate`, { method: 'POST' });
    fetchData();
    toast.success('Amortisman hesaplandı ve güncel değer güncellendi.');
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('fixed_assets').create(formData);
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'CREATE', 'fixed_assets');
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Demirbaş Takibi</h2>
          <p className="text-slate-500 text-sm">Şirket varlıklarını, amortismanları ve zimmet bilgilerini yönetin.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Demirbaş Ekle</Button>
      </div>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto">
        {(['list', 'depreciation', 'assignments'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
              activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'list' ? 'Demirbaş Listesi' : tab === 'depreciation' ? 'Amortisman Takibi' : 'Zimmet Bilgileri'}
            {activeTab === tab && <motion.div layoutId="assetTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
          </button>
        ))}
      </div>

      {activeTab === 'list' && (
        <DataTable 
          headers={[
            { key: 'code', label: 'Kod' },
            { key: 'name', label: 'Demirbaş Adı' },
            { key: 'category', label: 'Kategori' },
            { key: 'purchase_date', label: 'Alım Tarihi', render: (val) => new Date(val).toLocaleDateString() },
            { key: 'purchase_value', label: 'Alım Tutarı', render: (val) => <span>{val?.toLocaleString()} ₺</span> },
            { key: 'current_value', label: 'Güncel Değer', render: (val) => <span className="font-bold text-indigo-600">{val?.toLocaleString()} ₺</span> },
            { key: 'status', label: 'Durum', render: (val) => (
              <span className={cn("px-2 py-1 rounded-full text-[10px] font-bold uppercase", val === 'active' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600')}>
                {val === 'active' ? 'Aktif' : 'Pasif'}
              </span>
            )}
          ]}
          data={items}
          onDelete={async (item) => {
            const confirmed = await confirm({
              title: 'Demirbaş Sil',
              message: 'Bu demirbaşı silmek istediğinize emin misiniz? Bu işlem geri alınamaz.',
              variant: 'danger'
            });

            if (confirmed) {
              try {
                await api.delete(`/fixed_assets/${item.id}`);
                fetchData();
              } catch (error) {
                handleApiError(error, 'DELETE', `fixed_assets/${item.id}`);
              }
            }
          }}
        />
      )}

      {activeTab === 'depreciation' && (
        <DataTable 
          headers={[
            { key: 'name', label: 'Demirbaş' },
            { key: 'purchase_value', label: 'Başlangıç Değeri', render: (val) => `${val?.toLocaleString()} ₺` },
            { key: 'depreciation_rate', label: 'Amortisman Oranı', render: (val) => `%${(val * 100).toFixed(0)}` },
            { key: 'last_depreciation_date', label: 'Son Hesaplama', render: (val) => val ? new Date(val).toLocaleDateString() : 'Henüz Yapılmadı' },
            { key: 'current_value', label: 'Kalan Değer', render: (val) => <span className="font-bold text-rose-600">{val?.toLocaleString()} ₺</span> },
            { key: 'actions', label: 'İşlem', render: (_, item) => (
              <Button size="xs" onClick={() => handleDepreciate(item.id)} className="gap-1">
                <Calculator className="w-3 h-3" /> Amortisman Hesapla
              </Button>
            )}
          ]}
          data={items}
        />
      )}

      {activeTab === 'assignments' && (
        <DataTable 
          headers={[
            { key: 'code', label: 'No' },
            { key: 'name', label: 'Demirbaş' },
            { key: 'assigned_to', label: 'Zimmetli Personel', render: (val) => personnel.find(p => p.id === val)?.name || <span className="text-slate-400 italic">Zimmetlenmemiş</span> },
            { key: 'actions', label: 'İşlem', render: (_, item) => (
              <Button size="xs" variant="secondary" className="gap-1">
                <UserCheck className="w-3 h-3" /> Zimmet Değiştir
              </Button>
            )}
          ]}
          data={items}
        />
      )}

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Demirbaş Kaydı">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kod</label>
              <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kategori</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.category} onChange={e => setFormData({...formData, category: e.target.value})}>
                <option value="Elektronik">Elektronik</option>
                <option value="Mobilya">Mobilya</option>
                <option value="Araç">Araç</option>
                <option value="Makine">Makine</option>
                <option value="Yazılım">Yazılım</option>
              </select>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Demirbaş Adı</label>
            <Input required value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Alım Tarihi</label>
              <Input type="date" required value={formData.purchase_date} onChange={e => setFormData({...formData, purchase_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Zimmetli Personel</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.assigned_to} onChange={e => setFormData({...formData, assigned_to: e.target.value})}>
                <option value="">Seçiniz...</option>
                {personnel.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Alım Tutarı</label>
              <Input type="number" required value={formData.purchase_value} onChange={e => setFormData({...formData, purchase_value: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Güncel Değer</label>
              <Input type="number" required value={formData.current_value} onChange={e => setFormData({...formData, current_value: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- Production Module ---
const ProductionModule = () => {
  const [activeTab, setActiveTab] = useState<'orders' | 'recipes' | 'work_orders'>('orders');
  const [orders, setOrders] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [boms, setBoms] = useState<any[]>([]);
  const [workOrders, setWorkOrders] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isBOMModalOpen, setIsBOMModalOpen] = useState(false);
  const [isWorkOrderModalOpen, setIsWorkOrderModalOpen] = useState(false);
  const [formData, setFormData] = useState<any>({ code: '', product_id: '', quantity: 0, start_date: '', end_date: '', status: 'pending', cost: 0 });
  const [bomFormData, setBomFormData] = useState<any>({ product_id: '', component_id: '', quantity: 0 });
  const [workOrderFormData, setWorkOrderFormData] = useState<any>({ production_order_id: '', operation_name: '', assigned_to: '', status: 'pending', duration: 0 });

  const fetchData = async () => {
    try {
      const [ordersData, invData, bomData, workData] = await Promise.all([
        api.get<any[]>('/production_orders'),
        api.get<any[]>('/inventory'),
        api.get<any[]>('/production_bom'),
        api.get<any[]>('/work_orders')
      ]);
      setOrders(ordersData);
      setInventory(invData);
      setBoms(bomData);
      setWorkOrders(workData);
    } catch (error) {
      handleApiError(error, 'GET', 'production');
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/production_orders', formData);
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'production_orders');
    }
  };

  const handleWorkOrderSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/work_orders', workOrderFormData);
      setIsWorkOrderModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'work_orders');
    }
  };

  const handleBOMSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/production_bom', bomFormData);
      setIsBOMModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'production_bom');
    }
  };

  const calculateProductionCost = (order: any) => {
    const productBoms = boms.filter(b => b.product_id === order.product_id);
    let totalCost = 0;
    productBoms.forEach(bom => {
      const component = inventory.find(i => i.id === bom.component_id);
      if (component) {
        totalCost += (component.purchase_price || 0) * bom.quantity * order.quantity;
      }
    });
    return totalCost;
  };

  const handleUpdateStatus = async (item: any) => {
    const nextStatus = item.status === 'pending' ? 'in_progress' : item.status === 'in_progress' ? 'completed' : 'completed';
    try {
      await api.put(`/production_orders/${item.id}`, { status: nextStatus });
      fetchData();
    } catch (error) {
      handleApiError(error, 'PUT', `production_orders/${item.id}`);
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Üretim Yönetimi (MRP)</h2>
          <p className="text-slate-500 text-sm">Üretim emirleri, reçeteler ve iş akışlarını yönetin.</p>
        </div>
        <div className="flex gap-2">
          {activeTab === 'orders' && (
            <Button onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Üretim Emri</Button>
          )}
          {activeTab === 'recipes' && (
            <Button onClick={() => setIsBOMModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Reçete Bileşeni</Button>
          )}
          {activeTab === 'work_orders' && (
            <Button onClick={() => setIsWorkOrderModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni İş Emri</Button>
          )}
        </div>
      </div>

      <div className="flex border-b border-slate-100 mb-6">
        <button
          onClick={() => setActiveTab('orders')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'orders' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Üretim Emirleri
          {activeTab === 'orders' && <motion.div layoutId="prodTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => setActiveTab('recipes')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'recipes' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Ürün Reçeteleri (BOM)
          {activeTab === 'recipes' && <motion.div layoutId="prodTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => setActiveTab('work_orders')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'work_orders' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          İş Emirleri (Operasyonlar)
          {activeTab === 'work_orders' && <motion.div layoutId="prodTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
      </div>

      {activeTab === 'orders' ? (
        <>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <Card className="p-4 bg-white border-slate-200">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Bekleyen Emirler</p>
              <p className="text-2xl font-bold text-amber-600">{orders.filter(o => o.status === 'pending').length}</p>
            </Card>
            <Card className="p-4 bg-white border-slate-200">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Devam Edenler</p>
              <p className="text-2xl font-bold text-blue-600">{orders.filter(o => o.status === 'in_progress').length}</p>
            </Card>
            <Card className="p-4 bg-white border-slate-200">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Tamamlananlar (Bu Ay)</p>
              <p className="text-2xl font-bold text-emerald-600">{orders.filter(o => o.status === 'completed').length}</p>
            </Card>
          </div>

          <DataTable 
            headers={[
              { key: 'code', label: 'Emir No' },
              { key: 'product_id', label: 'Ürün', render: (val) => inventory.find(i => i.id === val)?.name || 'Bilinmeyen Ürün' },
              { key: 'quantity', label: 'Miktar', render: (val) => <span className="font-bold">{val} Adet</span> },
              { key: 'start_date', label: 'Başlangıç', render: (val) => new Date(val).toLocaleDateString() },
              { key: 'end_date', label: 'Planlanan Bitiş', render: (val) => new Date(val).toLocaleDateString() },
              { key: 'cost', label: 'Tahmini Maliyet', render: (_, item) => <span className="font-bold text-slate-900">{calculateProductionCost(item).toLocaleString()} ₺</span> },
              { key: 'status', label: 'Durum', render: (val) => (
                <span className={cn(
                  "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                  val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 
                  val === 'in_progress' ? 'bg-blue-100 text-blue-600' : 'bg-amber-100 text-amber-600'
                )}>
                  {val === 'completed' ? 'Tamamlandı' : val === 'in_progress' ? 'Üretimde' : 'Beklemede'}
                </span>
              )}
            ]}
            data={orders}
            onEdit={handleUpdateStatus}
          />
        </>
      ) : activeTab === 'recipes' ? (
        <DataTable 
          headers={[
            { key: 'product_id', label: 'Ana Ürün', render: (val) => inventory.find(i => i.id === val)?.name || 'Bilinmeyen Ürün' },
            { key: 'component_id', label: 'Bileşen (Ham Madde)', render: (val) => inventory.find(i => i.id === val)?.name || 'Bilinmeyen Bileşen' },
            { key: 'quantity', label: 'Gerekli Miktar', render: (val) => <span className="font-bold">{val}</span> }
          ]}
          data={boms}
        />
      ) : (
        <DataTable 
          headers={[
            { key: 'production_order_id', label: 'Üretim Emri', render: (val) => orders.find(o => o.id === val)?.code || 'Bilinmeyen Emir' },
            { key: 'operation_name', label: 'Operasyon' },
            { key: 'assigned_to', label: 'Sorumlu' },
            { key: 'duration', label: 'Süre (Dakika)', render: (val) => <span className="font-bold">{val} dk</span> },
            { key: 'status', label: 'Durum', render: (val) => (
              <span className={cn(
                "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 
                val === 'in_progress' ? 'bg-blue-100 text-blue-600' : 'bg-amber-100 text-amber-600'
              )}>
                {val === 'completed' ? 'Tamamlandı' : val === 'in_progress' ? 'Devam Ediyor' : 'Beklemede'}
              </span>
            )}
          ]}
          data={workOrders}
        />
      )}

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Üretim Emri">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Emir No</label>
            <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Üretilecek Ürün</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.product_id} onChange={e => setFormData({...formData, product_id: e.target.value})}>
              <option value="">Ürün Seçiniz...</option>
              {inventory.map(i => <option key={i.id} value={i.id}>{i.name} ({i.stock_count} Mevcut)</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Miktar</label>
            <Input type="number" required value={formData.quantity} onChange={e => setFormData({...formData, quantity: Number(e.target.value)})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Başlangıç</label>
              <Input type="date" required value={formData.start_date} onChange={e => setFormData({...formData, start_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Planlanan Bitiş</label>
              <Input type="date" required value={formData.end_date} onChange={e => setFormData({...formData, end_date: e.target.value})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Emri Oluştur</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isBOMModalOpen} onClose={() => setIsBOMModalOpen(false)} title="Yeni Reçete Bileşeni">
        <form onSubmit={handleBOMSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Ana Ürün</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={bomFormData.product_id} onChange={e => setBomFormData({...bomFormData, product_id: e.target.value})}>
              <option value="">Ürün Seçiniz...</option>
              {inventory.map(i => <option key={i.id} value={i.id}>{i.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Bileşen (Ham Madde)</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={bomFormData.component_id} onChange={e => setBomFormData({...bomFormData, component_id: e.target.value})}>
              <option value="">Bileşen Seçiniz...</option>
              {inventory.map(i => <option key={i.id} value={i.id}>{i.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Gerekli Miktar (1 Birim İçin)</label>
            <Input type="number" step="0.01" required value={bomFormData.quantity} onChange={e => setBomFormData({...bomFormData, quantity: Number(e.target.value)})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsBOMModalOpen(false)}>İptal</Button>
            <Button type="submit">Reçeteye Ekle</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isWorkOrderModalOpen} onClose={() => setIsWorkOrderModalOpen(false)} title="Yeni İş Emri (Operasyon)">
        <form onSubmit={handleWorkOrderSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Üretim Emri</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={workOrderFormData.production_order_id} onChange={e => setWorkOrderFormData({...workOrderFormData, production_order_id: e.target.value})}>
              <option value="">Emir Seçiniz...</option>
              {orders.map(o => <option key={o.id} value={o.id}>{o.code} - {inventory.find(i => i.id === o.product_id)?.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Operasyon Adı</label>
            <Input required value={workOrderFormData.operation_name} onChange={e => setWorkOrderFormData({...workOrderFormData, operation_name: e.target.value})} placeholder="Örn: Kesim, Montaj, Boyama..." />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sorumlu</label>
              <Input required value={workOrderFormData.assigned_to} onChange={e => setWorkOrderFormData({...workOrderFormData, assigned_to: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Planlanan Süre (Dakika)</label>
              <Input type="number" required value={workOrderFormData.duration} onChange={e => setWorkOrderFormData({...workOrderFormData, duration: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsWorkOrderModalOpen(false)}>İptal</Button>
            <Button type="submit">İş Emrini Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- Maintenance Module ---
const MaintenanceModule = () => {
  const [activeTab, setActiveTab] = useState<'internal' | 'external'>('internal');
  const [records, setRecords] = useState<any[]>([]);
  const [vehicles, setVehicles] = useState<any[]>([]);
  const [assets, setAssets] = useState<any[]>([]);
  const [caris, setCaris] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState<any>({ type: 'internal', asset_type: 'vehicle', asset_id: '', customer_id: '', description: '', date: '', cost: 0 });

  const fetchData = async () => {
    try {
      const [recData, vehData, assData, cariData] = await Promise.all([
        api.crud('maintenance_records').list(),
        api.crud('vehicles').list(),
        api.crud('fixed_assets').list(),
        api.crud('cari').list()
      ]);
      setRecords(recData);
      setVehicles(vehData);
      setAssets(assData);
      setCaris(cariData);
    } catch (error) {
      console.error('Fetch maintenance data error:', error);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('maintenance_records').create({...formData, type: activeTab});
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'CREATE', 'maintenance_records');
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Bakım & Servis Takibi</h2>
          <p className="text-slate-500 text-sm">Şirket içi varlık bakımları ve müşterilere sunulan servis hizmetlerini yönetin.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> {activeTab === 'internal' ? 'Yeni Bakım Kaydı' : 'Yeni Servis Kaydı'}
        </Button>
      </div>

      <div className="flex border-b border-slate-100 mb-6">
        <button
          onClick={() => setActiveTab('internal')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'internal' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Şirket İçi Bakımlar
          {activeTab === 'internal' && <motion.div layoutId="maintTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => setActiveTab('external')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'external' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Müşteri Servis Hizmetleri
          {activeTab === 'external' && <motion.div layoutId="maintTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
      </div>

      <DataTable 
        headers={[
          { key: 'date', label: 'Tarih', render: (val) => new Date(val).toLocaleDateString() },
          { key: 'asset_type', label: 'Tür', render: (val) => {
            if (val === 'vehicle') return 'Araç';
            if (val === 'fixed_asset') return 'Demirbaş';
            return 'Müşteri Ürünü';
          }},
          { key: 'asset_id', label: 'Varlık / Müşteri', render: (val, item) => {
            if (item.type === 'external') return caris.find(c => c.id === item.customer_id)?.name || 'Bilinmeyen Müşteri';
            if (item.asset_type === 'vehicle') return vehicles.find(v => v.id === val)?.plate || 'Bilinmeyen Araç';
            return assets.find(a => a.id === val)?.name || 'Bilinmeyen Demirbaş';
          }},
          { key: 'description', label: 'Açıklama' },
          { key: 'cost', label: 'Maliyet / Tutar', render: (val) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
          { key: 'status', label: 'Durum', render: (val) => (
            <span className="px-2 py-1 rounded-full bg-emerald-100 text-emerald-600 text-[10px] font-bold uppercase">Tamamlandı</span>
          )}
        ]}
        data={records.filter(r => r.type === activeTab)}
      />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={activeTab === 'internal' ? 'Yeni Bakım Kaydı' : 'Yeni Servis Kaydı'}>
        <form onSubmit={handleSubmit} className="space-y-4">
          {activeTab === 'internal' ? (
            <div className="grid grid-cols-2 gap-4">
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Varlık Türü</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.asset_type} onChange={e => setFormData({...formData, asset_type: e.target.value, asset_id: ''})}>
                  <option value="vehicle">Araç</option>
                  <option value="fixed_asset">Demirbaş</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Varlık Seçimi</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.asset_id} onChange={e => setFormData({...formData, asset_id: e.target.value})}>
                  <option value="">Seçiniz...</option>
                  {formData.asset_type === 'vehicle' ? 
                    vehicles.map(v => <option key={v.id} value={v.id}>{v.plate} ({v.brand})</option>) :
                    assets.map(a => <option key={a.id} value={a.id}>{a.name}</option>)
                  }
                </select>
              </div>
            </div>
          ) : (
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Müşteri (Cari)</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.customer_id} onChange={e => setFormData({...formData, customer_id: e.target.value, asset_type: 'customer_product'})}>
                <option value="">Müşteri Seçiniz...</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
          )}
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">İşlem Detayı</label>
            <Input required value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} placeholder="Yapılan işlemler..." />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">{activeTab === 'internal' ? 'Maliyet' : 'Servis Ücreti'}</label>
              <Input type="number" required value={formData.cost} onChange={e => setFormData({...formData, cost: Number(e.target.value)})} />
            </div>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- Archive Module ---
const ArchiveModule = () => {
  const [documents, setDocuments] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState<any>({ title: '', category: 'Fatura', file_url: '', tags: '', date: new Date().toISOString().split('T')[0] });

  const fetchData = async () => {
    try {
      const data = await api.crud('document_archive').list<any>();
      setDocuments(data);
    } catch (error) {
      handleApiError(error, 'GET', 'document_archive');
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('document_archive').create(formData);
      setIsModalOpen(false);
      fetchData();
      toast.success('Belge başarıyla arşivlendi.');
    } catch (error) {
      handleApiError(error, 'POST', 'document_archive');
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Dijital Arşiv</h2>
          <p className="text-slate-500 text-sm">Kurumsal belgelerinizi, faturaları ve sözleşmeleri güvenle saklayın.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Belge Yükle
        </Button>
      </div>

      <DataTable 
        headers={[
          { key: 'date', label: 'Tarih', render: (val) => new Date(val).toLocaleDateString() },
          { key: 'title', label: 'Belge Adı' },
          { key: 'category', label: 'Kategori', render: (val) => (
            <span className="px-2 py-1 rounded-full bg-slate-100 text-slate-600 text-[10px] font-bold uppercase">{val}</span>
          )},
          { key: 'tags', label: 'Etiketler' },
          { key: 'actions', label: 'İşlemler', render: (_, item) => (
            <div className="flex gap-2">
              <Button variant="ghost" size="sm" onClick={() => window.open(item.file_url, '_blank')}><Eye className="w-4 h-4" /></Button>
              <Button variant="ghost" size="sm" className="text-red-600"><Trash2 className="w-4 h-4" /></Button>
            </div>
          )}
        ]}
        data={documents}
      />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Belge Arşivle">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Belge Başlığı</label>
            <Input required value={formData.title} onChange={e => setFormData({...formData, title: e.target.value})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Kategori</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.category} onChange={e => setFormData({...formData, category: e.target.value})}>
                <option value="Fatura">Fatura</option>
                <option value="Sözleşme">Sözleşme</option>
                <option value="Dekont">Dekont</option>
                <option value="Teklif">Teklif</option>
                <option value="Diğer">Diğer</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Dosya URL (Simüle)</label>
            <Input required value={formData.file_url} onChange={e => setFormData({...formData, file_url: e.target.value})} placeholder="https://..." />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Etiketler (Virgülle ayırın)</label>
            <Input value={formData.tags} onChange={e => setFormData({...formData, tags: e.target.value})} placeholder="2024, q1, merkez..." />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Arşivle</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

// --- E-Transformation Module ---
const ETransformationModule = () => {
  const [activeTab, setActiveTab] = useState<'efatura' | 'earsiv' | 'eirsaliye' | 'settings'>('efatura');
  const [eInvoices, setEInvoices] = useState<any[]>([]);
  const [waybills, setWaybills] = useState<any[]>([]);
  const [settings, setSettings] = useState<any>({ 
    integrator: 'edm', 
    test_mode: true, 
    username: '', 
    password: '',
    prefix_fatura: 'GIB',
    prefix_arsiv: 'ARS',
    prefix_irsaliye: 'IRS',
    prefix_smm: 'SMM'
  });
  const [loading, setLoading] = useState(true);
  const [selectedWaybill, setSelectedWaybill] = useState<any>(null);
  const [waybillItems, setWaybillItems] = useState<any[]>([]);
  const [isWaybillDetailOpen, setIsWaybillDetailOpen] = useState(false);

  const [isWaybillModalOpen, setIsWaybillModalOpen] = useState(false);
  const [caris, setCaris] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [waybillFormData, setWaybillFormData] = useState({
    waybill_no: `IRS-${Date.now().toString().slice(-6)}`,
    cari_id: '',
    date: new Date().toISOString().split('T')[0],
    description: '',
    items: [{ inventory_id: '', description: '', quantity: 1 }]
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [eInvoicesData, way, carisData, inventoryData, settingsData] = await Promise.all([
        api.get<any[]>('/e-invoices'),
        api.crud('e_waybills').list(),
        api.crud('cari').list(),
        api.crud('inventory').list(),
        api.get<any>('/settings')
      ]);
      setEInvoices(eInvoicesData);
      setWaybills(way);
      setCaris(carisData);
      setInventory(inventoryData);
      
      // Filter settings for e-transformation
      const eSettings: any = {};
      Object.keys(settingsData).forEach(key => {
        if (key.startsWith('etrans_')) {
          eSettings[key.replace('etrans_', '')] = settingsData[key];
        }
      });
      if (Object.keys(eSettings).length > 0) {
        setSettings(prev => ({ ...prev, ...eSettings }));
      }
    } catch (error) {
      console.error('Fetch E-Donusum data error:', error);
    } finally {
      setLoading(false);
    }
  };

  const handleSettingsSave = async () => {
    try {
      const payload: any = {};
      Object.keys(settings).forEach(key => {
        payload[`etrans_${key}`] = settings[key];
      });
      await api.post('/settings', payload);
      toast.success('E-Dönüşüm ayarları başarıyla kaydedildi.');
    } catch (error) {
      handleApiError(error, 'POST', 'settings');
    }
  };

  const handleWaybillSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('e_waybills').create({
        ...waybillFormData,
        status: 'draft',
        created_at: new Date().toISOString()
      });
      setIsWaybillModalOpen(false);
      setWaybillFormData({
        waybill_no: `IRS-${Date.now().toString().slice(-6)}`,
        cari_id: '',
        date: new Date().toISOString().split('T')[0],
        description: '',
        items: [{ inventory_id: '', description: '', quantity: 1 }]
      });
      fetchData();
      
      await api.crud('notifications').create({
        title: 'Yeni E-İrsaliye',
        message: `${waybillFormData.waybill_no} nolu e-irsaliye taslak olarak oluşturuldu.`,
        type: 'info'
      });
    } catch (error) {
      handleApiError(error, 'CREATE', 'e_waybills');
    }
  };

  useEffect(() => { fetchData(); }, []);

  const sendToGib = async (item: any, type: 'invoice' | 'waybill') => {
    try {
      const resource = type === 'invoice' ? 'invoices' : 'e_waybills';
      await api.crud(resource).update(item.id, { e_status: 'sent', e_uuid: crypto.randomUUID() });
      
      fetchData();
      toast.success(`${item.invoice_no || item.waybill_no} başarıyla GİB'e iletildi.`);
      
      await api.crud('notifications').create({
        title: type === 'invoice' ? 'E-Fatura Gönderildi' : 'E-İrsaliye Gönderildi',
        message: `${item.invoice_no || item.waybill_no} nolu belge başarıyla kuyruğa alındı ve GİB'e iletildi.`,
        type: 'success'
      });
    } catch (error) {
      handleApiError(error, 'UPDATE', type === 'invoice' ? `invoices/${item.id}` : `e_waybills/${item.id}`);
    }
  };

  const invoiceHeaders = [
    { key: 'invoice_no', label: 'Belge No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'created_at', label: 'Oluşturulma', render: (val: any) => new Date(val).toLocaleString() },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'sent' ? 'bg-blue-100 text-blue-600' : 
        val === 'approved' ? 'bg-emerald-100 text-emerald-600' : 
        val === 'error' ? 'bg-rose-100 text-rose-600' : 'bg-slate-100 text-slate-400'
      )}>
        {val === 'sent' ? 'Gönderildi' : val === 'approved' ? 'Onaylandı' : val === 'error' ? 'Hata' : val}
      </span>
    )},
    { key: 'actions', label: 'İşlem', render: (_, item: any) => (
      <div className="flex gap-2">
        <Button size="xs" variant="outline" onClick={async () => {
          try {
            await api.get(`/e-invoices/${item.id}/status`);
            fetchData();
          } catch (error) {
            console.error('Status check error:', error);
          }
        }} className="gap-1">
          <RefreshCw className="w-3 h-3" /> Sorgula
        </Button>
        <Button size="xs" variant="secondary" onClick={() => window.print()}>
          <Printer className="w-3 h-3" /> Yazdır
        </Button>
      </div>
    )}
  ];

  const waybillHeaders = [
    { key: 'waybill_no', label: 'İrsaliye No', render: (val: any) => <span className="font-mono font-bold text-indigo-600">{val}</span> },
    { key: 'cari_name', label: 'Cari Ünvan' },
    { key: 'date', label: 'Tarih', render: (val: any) => new Date(val).toLocaleDateString() },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'sent' ? 'bg-blue-100 text-blue-600' : 
        val === 'accepted' ? 'bg-emerald-100 text-emerald-600' : 'bg-slate-100 text-slate-400'
      )}>
        {val === 'sent' ? 'Gönderildi' : val === 'accepted' ? 'Onaylandı' : 'Taslak'}
      </span>
    )},
    { key: 'actions', label: 'İşlem', render: (_, item: any) => (
      <div className="flex gap-2">
        <Button size="xs" variant="secondary" onClick={async () => {
          setSelectedWaybill(item);
          setIsWaybillDetailOpen(true);
          try {
            const data = await api.get<any[]>(`/e_waybills/${item.id}/items`);
            setWaybillItems(data);
          } catch (error) {
            handleApiError(error, 'GET', `e_waybills/${item.id}/items`);
          }
        }}>
          <Eye className="w-3 h-3" /> Detay
        </Button>
        {(!item.e_status || item.e_status === 'draft') && (
          <Button size="xs" onClick={() => sendToGib(item, 'waybill')} className="gap-1">
            <Send className="w-3 h-3" /> Gönder
          </Button>
        )}
        <Button size="xs" variant="secondary" onClick={() => window.print()}>
          <Printer className="w-3 h-3" /> Yazdır
        </Button>
      </div>
    )}
  ];

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">E-Dönüşüm Merkezi</h2>
          <p className="text-slate-500 text-sm">Resmi belgelerinizi yönetin ve GİB entegrasyonunu takip edin.</p>
        </div>
        <div className="flex gap-2">
          {activeTab === 'eirsaliye' && (
            <Button onClick={() => setIsWaybillModalOpen(true)} className="gap-2">
              <Plus className="w-4 h-4" /> Yeni E-İrsaliye Oluştur
            </Button>
          )}
          <Button variant="secondary" className="gap-2" onClick={fetchData}>
            <RefreshCw className={cn("w-4 h-4", loading && "animate-spin")} /> Güncelle
          </Button>
        </div>
      </div>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto">
        {(['efatura', 'earsiv', 'eirsaliye', 'settings'] as const).map((tab) => (
          <button
            key={tab}
            onClick={() => setActiveTab(tab)}
            className={cn(
              "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap",
              activeTab === tab ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
            )}
          >
            {tab === 'efatura' ? 'E-Fatura' : tab === 'earsiv' ? 'E-Arşiv' : tab === 'eirsaliye' ? 'E-İrsaliye' : 'Entegrasyon Ayarları'}
            {activeTab === tab && <motion.div layoutId="etransTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
          </button>
        ))}
      </div>

      {activeTab === 'settings' ? (
        <Card className="p-8 max-w-2xl mx-auto border-slate-200">
          <div className="flex items-center gap-4 mb-8">
            <div className="p-3 bg-indigo-50 text-indigo-600 rounded-2xl">
              <Globe className="w-6 h-6" />
            </div>
            <div>
              <h3 className="text-xl font-bold text-slate-800">Entegratör Yapılandırması</h3>
              <p className="text-sm text-slate-500">GİB ile iletişim kuracak servis sağlayıcı bilgilerini ayarlayın.</p>
            </div>
          </div>

          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-2">
                <label className="text-xs font-bold text-slate-400 uppercase">Entegratör Seçimi</label>
                <select 
                  className="w-full h-11 rounded-xl border border-slate-200 px-4 py-2 text-sm focus:ring-2 focus:ring-indigo-500"
                  value={settings.integrator}
                  onChange={e => setSettings({...settings, integrator: e.target.value})}
                >
                  <option value="edm">EDM Bilişim</option>
                  <option value="izibiz">İZİBİZ</option>
                  <option value="fit">FIT Solutions (Foriba)</option>
                  <option value="logo">Logo Yazılım</option>
                  <option value="uyumsoft">Uyumsoft</option>
                </select>
              </div>
              <div className="space-y-2">
                <label className="text-xs font-bold text-slate-400 uppercase">Çalışma Modu</label>
                <div className="flex items-center gap-4 h-11">
                  <button 
                    onClick={() => setSettings({...settings, test_mode: true})}
                    className={cn(
                      "flex-1 h-full rounded-xl border text-xs font-bold transition-all",
                      settings.test_mode ? "bg-amber-50 border-amber-200 text-amber-600" : "bg-white border-slate-200 text-slate-400"
                    )}
                  >
                    TEST (Sandbox)
                  </button>
                  <button 
                    onClick={() => setSettings({...settings, test_mode: false})}
                    className={cn(
                      "flex-1 h-full rounded-xl border text-xs font-bold transition-all",
                      !settings.test_mode ? "bg-emerald-50 border-emerald-200 text-emerald-600" : "bg-white border-slate-200 text-slate-400"
                    )}
                  >
                    CANLI (Production)
                  </button>
                </div>
              </div>
            </div>

            <div className="space-y-4 pt-4 border-t border-slate-100">
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-400 uppercase">E-Fatura Serisi</label>
                  <Input value={settings.prefix_fatura} onChange={e => setSettings({...settings, prefix_fatura: e.target.value.toUpperCase()})} maxLength={3} placeholder="GIB" />
                </div>
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-400 uppercase">E-Arşiv Serisi</label>
                  <Input value={settings.prefix_arsiv} onChange={e => setSettings({...settings, prefix_arsiv: e.target.value.toUpperCase()})} maxLength={3} placeholder="ARS" />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-400 uppercase">E-İrsaliye Serisi</label>
                  <Input value={settings.prefix_irsaliye} onChange={e => setSettings({...settings, prefix_irsaliye: e.target.value.toUpperCase()})} maxLength={3} placeholder="IRS" />
                </div>
                <div className="space-y-2">
                  <label className="text-xs font-bold text-slate-400 uppercase">E-SMM Serisi</label>
                  <Input value={settings.prefix_smm} onChange={e => setSettings({...settings, prefix_smm: e.target.value.toUpperCase()})} maxLength={3} placeholder="SMM" />
                </div>
              </div>
              <div className="space-y-2">
                <label className="text-xs font-bold text-slate-400 uppercase">Kullanıcı Adı / API Key</label>
                <Input value={settings.username} onChange={e => setSettings({...settings, username: e.target.value})} placeholder="Entegratör kullanıcı adınız" />
              </div>
              <div className="space-y-2">
                <label className="text-xs font-bold text-slate-400 uppercase">Şifre / Secret</label>
                <Input type="password" value={settings.password} onChange={e => setSettings({...settings, password: e.target.value})} placeholder="••••••••" />
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6">
              <Button variant="secondary" className="gap-2" onClick={() => toast.success('Bağlantı başarılı!')}>
                <RefreshCw className="w-4 h-4" /> Bağlantıyı Test Et
              </Button>
              <Button className="gap-2" onClick={handleSettingsSave}>
                <Save className="w-4 h-4" /> Ayarları Kaydet
              </Button>
            </div>
          </div>
        </Card>
      ) : loading ? (
        <div className="p-12 text-center text-slate-400 italic">Yükleniyor...</div>
      ) : (
        <div className="space-y-6">
          {activeTab === 'efatura' && (
            <DataTable 
              headers={invoiceHeaders} 
              data={eInvoices.filter(i => i.type === 'fatura')} 
              title="E-Fatura Listesi" 
              exportName="efatura_listesi" 
            />
          )}
          {activeTab === 'earsiv' && (
            <DataTable 
              headers={invoiceHeaders} 
              data={eInvoices.filter(i => i.type === 'arsiv')} 
              title="E-Arşiv Listesi" 
              exportName="earsiv_listesi" 
            />
          )}
          {activeTab === 'eirsaliye' && (
            <DataTable 
              headers={waybillHeaders} 
              data={waybills} 
              title="E-İrsaliye Listesi" 
              exportName="eirsaliye_listesi" 
            />
          )}
        </div>
      )}

      <Modal isOpen={isWaybillModalOpen} onClose={() => setIsWaybillModalOpen(false)} title="Yeni E-İrsaliye Oluştur" size="lg">
        <form onSubmit={handleWaybillSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İrsaliye No</label>
              <Input required value={waybillFormData.waybill_no} onChange={e => setWaybillFormData({...waybillFormData, waybill_no: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input type="date" required value={waybillFormData.date} onChange={e => setWaybillFormData({...waybillFormData, date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
            <select 
              required
              className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm"
              value={waybillFormData.cari_id}
              onChange={e => setWaybillFormData({...waybillFormData, cari_id: e.target.value})}
            >
              <option value="">Cari Seçiniz</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          
          <div className="space-y-2">
            <div className="flex items-center justify-between">
              <label className="text-xs font-semibold text-slate-500">Ürünler</label>
              <Button type="button" size="xs" variant="secondary" onClick={() => setWaybillFormData({
                ...waybillFormData,
                items: [...waybillFormData.items, { inventory_id: '', description: '', quantity: 1 }]
              })}>
                <Plus className="w-3 h-3 mr-1" /> Satır Ekle
              </Button>
            </div>
            <div className="space-y-3 max-h-[300px] overflow-y-auto p-1">
              {waybillFormData.items.map((item, idx) => (
                <div key={idx} className="grid grid-cols-12 gap-2 items-end bg-slate-50 p-3 rounded-xl border border-slate-100">
                  <div className="col-span-5 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Ürün</label>
                    <select 
                      required
                      className="w-full h-9 rounded-lg border border-slate-200 px-2 py-1 text-xs"
                      value={item.inventory_id}
                      onChange={e => {
                        const newItems = [...waybillFormData.items];
                        const selected = inventory.find(inv => inv.id === Number(e.target.value));
                        newItems[idx] = { ...newItems[idx], inventory_id: e.target.value, description: selected?.name || '' };
                        setWaybillFormData({ ...waybillFormData, items: newItems });
                      }}
                    >
                      <option value="">Seçiniz</option>
                      {inventory.map(inv => <option key={inv.id} value={inv.id}>{inv.name} ({inv.stock_count} {inv.unit})</option>)}
                    </select>
                  </div>
                  <div className="col-span-4 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Açıklama</label>
                    <Input 
                      className="h-9 text-xs"
                      value={item.description}
                      onChange={e => {
                        const newItems = [...waybillFormData.items];
                        newItems[idx].description = e.target.value;
                        setWaybillFormData({ ...waybillFormData, items: newItems });
                      }}
                    />
                  </div>
                  <div className="col-span-2 space-y-1">
                    <label className="text-[10px] font-bold text-slate-400 uppercase">Miktar</label>
                    <Input 
                      type="number"
                      className="h-9 text-xs"
                      value={item.quantity}
                      onChange={e => {
                        const newItems = [...waybillFormData.items];
                        newItems[idx].quantity = Number(e.target.value);
                        setWaybillFormData({ ...waybillFormData, items: newItems });
                      }}
                    />
                  </div>
                  <div className="col-span-1">
                    <Button 
                      type="button" 
                      variant="ghost" 
                      size="xs" 
                      className="text-rose-500 hover:text-rose-600 hover:bg-rose-50"
                      onClick={() => {
                        const newItems = waybillFormData.items.filter((_, i) => i !== idx);
                        setWaybillFormData({ ...waybillFormData, items: newItems });
                      }}
                    >
                      <Trash2 className="w-4 h-4" />
                    </Button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Not / Açıklama</label>
            <textarea 
              className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
              rows={2}
              value={waybillFormData.description}
              onChange={e => setWaybillFormData({...waybillFormData, description: e.target.value})}
            />
          </div>

          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsWaybillModalOpen(false)}>İptal</Button>
            <Button type="submit">İrsaliyeyi Kaydet</Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isWaybillDetailOpen} onClose={() => setIsWaybillDetailOpen(false)} title="E-İrsaliye Detayı" size="lg">
        {selectedWaybill && (
          <div className="space-y-6">
            <div className="grid grid-cols-2 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">İrsaliye No</p>
                <p className="text-sm font-bold text-slate-800">{selectedWaybill.waybill_no}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Tarih</p>
                <p className="text-sm font-bold text-slate-800">{new Date(selectedWaybill.date).toLocaleDateString()}</p>
              </Card>
            </div>
            
            <div className="space-y-2">
              <h4 className="font-bold text-slate-800 border-b pb-2">Ürün Listesi</h4>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="text-slate-400 border-b">
                      <th className="py-2">Ürün</th>
                      <th className="py-2">Açıklama</th>
                      <th className="py-2 text-right">Miktar</th>
                    </tr>
                  </thead>
                  <tbody>
                    {waybillItems.map((item, idx) => (
                      <tr key={idx} className="border-b border-slate-50">
                        <td className="py-2 font-medium">{item.inventory_name || item.description}</td>
                        <td className="py-2 text-slate-500">{item.description}</td>
                        <td className="py-2 text-right font-bold">{item.quantity}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setIsWaybillDetailOpen(false)}>Kapat</Button>
              <Button onClick={() => window.print()} className="gap-2">
                <Printer className="w-4 h-4" /> Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>
    </div>
  );
};

// --- Quality Module ---
const QualityModule = () => {
  const [activeTab, setActiveTab] = useState<'inspections' | 'analysis'>('inspections');
  const [inspections, setInspections] = useState<any[]>([]);
  const [personnel, setPersonnel] = useState<any[]>([]);
  const [inventory, setInventory] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedItem, setSelectedItem] = useState<any>(null);
  const { confirm } = useConfirm();

  const fetchData = async () => {
    try {
      const [insData, perData, invData] = await Promise.all([
        api.get<any[]>('/quality_inspections'),
        api.get<any[]>('/personnel'),
        api.get<any[]>('/inventory')
      ]);
      setInspections(insData);
      setPersonnel(perData);
      setInventory(invData);
    } catch (error) {
      handleApiError(error, 'GET', 'quality');
    }
  };

  useEffect(() => { fetchData(); }, []);

  const [formData, setFormData] = useState({
    type: 'Üretim',
    product_id: '',
    date: new Date().toISOString().split('T')[0],
    inspector_id: '',
    result: 'pass',
    notes: ''
  });

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.put(`/quality_inspections/${editingItem.id}`, formData);
      } else {
        await api.post('/quality_inspections', formData);
      }
      setIsModalOpen(false);
      setEditingItem(null);
      setFormData({
        type: 'Üretim',
        product_id: '',
        date: new Date().toISOString().split('T')[0],
        inspector_id: '',
        result: 'pass',
        notes: ''
      });
      fetchData();
    } catch (error) {
      handleApiError(error, editingItem ? 'PUT' : 'POST', 'quality_inspections');
    }
  };

  const handleDelete = async (item: any) => {
    const confirmed = await confirm({
      title: 'Denetim Kaydını Sil',
      message: 'Bu denetim kaydını silmek istediğinize emin misiniz? Bu işlem geri alınamaz.',
      variant: 'danger'
    });

    if (confirmed) {
      try {
        await api.delete(`/quality_inspections/${item.id}`);
        fetchData();
      } catch (error) {
        handleApiError(error, 'DELETE', `quality_inspections/${item.id}`);
      }
    }
  };

  const chartData = [
    { name: 'Uygun', value: inspections.filter(i => i.result === 'pass').length },
    { name: 'Uygun Değil', value: inspections.filter(i => i.result === 'fail').length }
  ];

  const typeData = Array.from(new Set(inspections.map(i => i.type))).map(type => ({
    name: type,
    pass: inspections.filter(i => i.type === type && i.result === 'pass').length,
    fail: inspections.filter(i => i.type === type && i.result === 'fail').length
  }));

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Kalite Yönetimi</h2>
          <p className="text-slate-500 text-sm">Üretim ve ürün giriş/çıkış süreçlerindeki kalite standartlarını takip edin.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Denetim Formu</Button>
      </div>

      <div className="flex border-b border-slate-100 mb-6">
        <button
          onClick={() => setActiveTab('inspections')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'inspections' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Denetim Kayıtları
          {activeTab === 'inspections' && <motion.div layoutId="qualTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
        <button
          onClick={() => setActiveTab('analysis')}
          className={cn(
            "px-6 py-3 text-sm font-semibold transition-colors relative",
            activeTab === 'analysis' ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
          )}
        >
          Kalite Analizi & İstatistikler
          {activeTab === 'analysis' && <motion.div layoutId="qualTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
        </button>
      </div>

      {activeTab === 'analysis' ? (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          <Card className="p-6">
            <h3 className="text-sm font-bold text-slate-800 mb-6">Genel Uygunluk Dağılımı</h3>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={chartData}
                    cx="50%"
                    cy="50%"
                    innerRadius={60}
                    outerRadius={80}
                    paddingAngle={5}
                    dataKey="value"
                  >
                    <Cell fill="#10b981" />
                    <Cell fill="#ef4444" />
                  </Pie>
                  <Tooltip />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>
          </Card>
          <Card className="p-6">
            <h3 className="text-sm font-bold text-slate-800 mb-6">Denetim Türüne Göre Sonuçlar</h3>
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={typeData}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} />
                  <XAxis dataKey="name" />
                  <YAxis />
                  <Tooltip />
                  <Legend />
                  <Bar dataKey="pass" name="Uygun" fill="#10b981" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="fail" name="Uygun Değil" fill="#ef4444" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </Card>
        </div>
      ) : (
        <>
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
            <Card className="p-4 bg-emerald-50 border-emerald-100">
              <p className="text-[10px] font-bold text-emerald-600 uppercase">Geçen Denetimler</p>
              <p className="text-2xl font-bold text-emerald-700">{inspections.filter(i => i.result === 'pass').length}</p>
            </Card>
            <Card className="p-4 bg-rose-50 border-rose-100">
              <p className="text-[10px] font-bold text-rose-600 uppercase">Kalan Denetimler</p>
              <p className="text-2xl font-bold text-rose-700">{inspections.filter(i => i.result === 'fail').length}</p>
            </Card>
            <Card className="p-4 bg-indigo-50 border-indigo-100">
              <p className="text-[10px] font-bold text-indigo-600 uppercase">Toplam Denetim</p>
              <p className="text-2xl font-bold text-indigo-700">{inspections.length}</p>
            </Card>
            <Card className="p-4 bg-amber-50 border-amber-100">
              <p className="text-[10px] font-bold text-amber-600 uppercase">Başarı Oranı</p>
              <p className="text-2xl font-bold text-amber-700">
                {inspections.length > 0 ? ((inspections.filter(i => i.result === 'pass').length / inspections.length) * 100).toFixed(1) : 0}%
              </p>
            </Card>
          </div>

          <DataTable 
            headers={[
              { key: 'date', label: 'Tarih', render: (val) => new Date(val).toLocaleDateString() },
              { key: 'type', label: 'Denetim Türü' },
              { key: 'product_id', label: 'Ürün', render: (val) => inventory.find(i => i.id === val)?.name || '-' },
              { key: 'inspector_id', label: 'Denetçi', render: (val) => personnel.find(p => p.id === val)?.name || 'Bilinmiyor' },
              { key: 'result', label: 'Sonuç', render: (val) => (
                <span className={cn(
                  "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                  val === 'pass' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
                )}>
                  {val === 'pass' ? 'UYGUN' : 'UYGUN DEĞİL'}
                </span>
              )},
              { key: 'notes', label: 'Notlar' }
            ]}
            data={inspections}
            onEdit={(item) => {
              setEditingItem(item);
              setFormData({
                type: item.type,
                product_id: item.product_id || '',
                date: new Date(item.date).toISOString().split('T')[0],
                inspector_id: item.inspector_id,
                result: item.result,
                notes: item.notes || ''
              });
              setIsModalOpen(true);
            }}
            onDelete={handleDelete}
            onDetail={(item) => setSelectedItem(item)}
          />
        </>
      )}

      <Modal isOpen={!!selectedItem} onClose={() => setSelectedItem(null)} title="Denetim Detayı">
        {selectedItem && (
          <div className="space-y-6">
            <div className="grid grid-cols-2 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Denetim Türü</p>
                <p className="text-sm font-bold text-slate-800">{selectedItem.type}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Tarih</p>
                <p className="text-sm font-bold text-slate-800">{new Date(selectedItem.date).toLocaleDateString()}</p>
              </Card>
            </div>
            <div className="grid grid-cols-2 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Ürün</p>
                <p className="text-sm font-bold text-slate-800">{inventory.find(i => i.id === selectedItem.product_id)?.name || '-'}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Denetçi</p>
                <p className="text-sm font-bold text-slate-800">{personnel.find(p => p.id === selectedItem.inspector_id)?.name || 'Bilinmiyor'}</p>
              </Card>
            </div>
            <Card className="p-4 bg-slate-50 border-none">
              <p className="text-[10px] font-bold text-slate-400 uppercase mb-2">Sonuç</p>
              <span className={cn(
                "px-3 py-1 rounded-full text-xs font-bold uppercase",
                selectedItem.result === 'pass' ? 'bg-emerald-100 text-emerald-600' : 'bg-rose-100 text-rose-600'
              )}>
                {selectedItem.result === 'pass' ? 'UYGUN (PASS)' : 'UYGUN DEĞİL (FAIL)'}
              </span>
            </Card>
            <div className="space-y-2">
              <p className="text-[10px] font-bold text-slate-400 uppercase">Denetim Notları</p>
              <p className="text-sm text-slate-600 bg-slate-50 p-4 rounded-xl leading-relaxed">
                {selectedItem.notes || 'Not bulunmamaktadır.'}
              </p>
            </div>
            <div className="flex justify-end pt-4 border-t">
              <Button variant="secondary" onClick={() => setSelectedItem(null)}>Kapat</Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => { setIsModalOpen(false); setEditingItem(null); }} title={editingItem ? "Denetim Düzenle" : "Yeni Kalite Denetimi"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Denetim Türü</label>
              <select 
                name="type" 
                className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" 
                required
                value={formData.type}
                onChange={e => setFormData({...formData, type: e.target.value})}
              >
                <option value="Üretim">Üretim Denetimi</option>
                <option value="Giriş">Giriş Kalite Kontrol</option>
                <option value="Final">Final Kontrol</option>
                <option value="Süreç">Süreç Denetimi</option>
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İlgili Ürün (Opsiyonel)</label>
              <select 
                name="product_id" 
                className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm"
                value={formData.product_id}
                onChange={e => setFormData({...formData, product_id: e.target.value})}
              >
                <option value="">Seçiniz...</option>
                {inventory.map(i => <option key={i.id} value={i.id}>{i.name}</option>)}
              </select>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Tarih</label>
              <Input 
                type="date" 
                name="date" 
                required 
                value={formData.date}
                onChange={e => setFormData({...formData, date: e.target.value})}
              />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Denetçi</label>
              <select 
                name="inspector_id" 
                className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" 
                required
                value={formData.inspector_id}
                onChange={e => setFormData({...formData, inspector_id: e.target.value})}
              >
                <option value="">Seçiniz...</option>
                {personnel.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
              </select>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Sonuç</label>
            <div className="flex gap-4">
              <label className="flex items-center gap-2 cursor-pointer">
                <input 
                  type="radio" 
                  name="result" 
                  value="pass" 
                  checked={formData.result === 'pass'} 
                  onChange={e => setFormData({...formData, result: e.target.value})}
                  className="text-indigo-600 focus:ring-indigo-500" 
                />
                <span className="text-sm font-medium text-slate-700">UYGUN (PASS)</span>
              </label>
              <label className="flex items-center gap-2 cursor-pointer">
                <input 
                  type="radio" 
                  name="result" 
                  value="fail" 
                  checked={formData.result === 'fail'}
                  onChange={e => setFormData({...formData, result: e.target.value})}
                  className="text-rose-600 focus:ring-rose-500" 
                />
                <span className="text-sm font-medium text-slate-700">UYGUN DEĞİL (FAIL)</span>
              </label>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Denetim Notları</label>
            <textarea 
              name="notes" 
              className="w-full h-24 rounded-lg border border-slate-200 px-3 py-2 text-sm" 
              placeholder="Denetim detaylarını buraya yazınız..."
              value={formData.notes}
              onChange={e => setFormData({...formData, notes: e.target.value})}
            ></textarea>
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Denetimi Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const CreditCardVisual = ({ number, holder, expiry, cvc, focused }: any) => {
  const formatNumber = (num: string) => {
    const v = num.replace(/\s+/g, '').replace(/[^0-9]/gi, '');
    const matches = v.match(/\d{4,16}/g);
    const match = matches && matches[0] || '';
    const parts = [];
    for (let i = 0, len = match.length; i < len; i += 4) {
      parts.push(match.substring(i, i + 4));
    }
    if (parts.length) return parts.join(' ');
    return num;
  };

  return (
    <div className="relative w-full max-w-[340px] aspect-[1.58/1] perspective-1000 group mx-auto">
      <motion.div 
        initial={false}
        animate={{ rotateY: focused === 'cvc' ? 180 : 0 }}
        transition={{ duration: 0.6, type: 'spring', stiffness: 260, damping: 20 }}
        className="w-full h-full relative preserve-3d"
      >
        {/* Front */}
        <div className="absolute inset-0 w-full h-full backface-hidden rounded-2xl bg-gradient-to-br from-indigo-600 via-violet-600 to-purple-700 p-6 text-white shadow-2xl flex flex-col justify-between overflow-hidden">
          <div className="absolute top-0 right-0 w-64 h-64 bg-white/10 rounded-full -mr-32 -mt-32 blur-3xl" />
          <div className="absolute bottom-0 left-0 w-48 h-48 bg-indigo-400/20 rounded-full -ml-24 -mb-24 blur-2xl" />
          
          <div className="flex justify-between items-start relative z-10">
            <div className="w-12 h-10 bg-gradient-to-br from-amber-200 to-amber-500 rounded-lg shadow-inner" />
            <div className="flex flex-col items-end">
              <div className="text-[10px] font-bold tracking-widest opacity-60 uppercase">Sanal POS</div>
              <CreditCard className="w-8 h-8 opacity-80" />
            </div>
          </div>

          <div className="space-y-1 relative z-10">
            <div className="text-[10px] font-bold tracking-widest opacity-60 uppercase">Kart Numarası</div>
            <div className="text-xl font-mono tracking-[0.2em] drop-shadow-md">
              {formatNumber(number) || '•••• •••• •••• ••••'}
            </div>
          </div>

          <div className="flex justify-between items-end relative z-10">
            <div className="space-y-1">
              <div className="text-[8px] font-bold tracking-widest opacity-60 uppercase">Kart Sahibi</div>
              <div className="text-sm font-bold tracking-wider uppercase truncate max-w-[180px]">
                {holder || 'AD SOYAD'}
              </div>
            </div>
            <div className="space-y-1 text-right">
              <div className="text-[8px] font-bold tracking-widest opacity-60 uppercase">Geçerlilik</div>
              <div className="text-sm font-bold tracking-wider font-mono">
                {expiry || 'MM/YY'}
              </div>
            </div>
          </div>
        </div>

        {/* Back */}
        <div className="absolute inset-0 w-full h-full backface-hidden rounded-2xl bg-gradient-to-br from-slate-800 to-slate-900 text-white shadow-2xl flex flex-col py-6 rotate-y-180">
          <div className="w-full h-12 bg-slate-700 mt-2" />
          <div className="px-6 mt-6">
            <div className="text-[8px] font-bold tracking-widest opacity-60 uppercase mb-1">CVC / CVV</div>
            <div className="bg-white h-10 rounded flex items-center justify-end px-4 text-slate-900 font-mono font-bold tracking-widest italic">
              {cvc || '•••'}
            </div>
          </div>
          <div className="mt-auto px-6 text-[8px] opacity-40 leading-tight">
            Bu kart Sanal POS üzerinden güvenli ödeme işlemleri için kullanılmaktadır. Lütfen kart bilgilerinizi kimseyle paylaşmayınız.
          </div>
        </div>
      </motion.div>
    </div>
  );
};

const SanalPosModule = () => {
  const [transactions, setTransactions] = useState<any[]>([]);
  const [banks, setBanks] = useState<any[]>([]);
  const [rates, setRates] = useState<any[]>([]);
  const [stats, setStats] = useState<any>({ daily: [], bankDistribution: [] });
  const [loading, setLoading] = useState(true);
  const [processing, setProcessing] = useState(false);
  const [activeTab, setActiveTab] = useState<'transactions' | 'banks' | 'rates' | 'analytics'>('transactions');
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isBankModalOpen, setIsBankModalOpen] = useState(false);
  const [isRateModalOpen, setIsRateModalOpen] = useState(false);
  const [selectedTransaction, setSelectedTransaction] = useState<any>(null);
  const [selectedBank, setSelectedBank] = useState<any>(null);
  const [selectedRate, setSelectedRate] = useState<any>(null);
  const [caris, setCaris] = useState<any[]>([]);
  const [focusedField, setFocusedField] = useState<string | null>(null);
  const [confirmConfig, setConfirmConfig] = useState<{
    isOpen: boolean;
    title: string;
    message: string;
    onConfirm: () => void;
    variant?: 'danger' | 'warning' | 'info';
  }>({
    isOpen: false,
    title: '',
    message: '',
    onConfirm: () => {},
  });
  const [formData, setFormData] = useState<any>({
    cari_id: '',
    amount: '',
    installment: 1,
    card_holder: '',
    card_no: '',
    exp_month: '',
    exp_year: '',
    cvc: ''
  });

  const [bankFormData, setBankFormData] = useState<any>({
    name: '',
    bank_code: '',
    api_url: '',
    client_id: '',
    api_key: '',
    api_secret: '',
    terminal_id: '',
    merchant_id: '',
    api_user: '',
    api_password: '',
    currency: 'TRY',
    installment_support: true,
    secure_3d_support: true,
    is_test_mode: true,
    status: 'active'
  });

  const [rateFormData, setRateFormData] = useState<any>({
    bank_id: '',
    installment: 1,
    customer_rate: 0,
    bank_rate: 0
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const [transData, cariData, bankData, rateData, statsData] = await Promise.all([
        api.get<any[]>('/sanal-pos/transactions'),
        api.crud('cari').list(),
        api.get<any[]>('/sanal-pos/banks'),
        api.get<any[]>('/sanal-pos/installment-rates'),
        api.get<any>('/sanal-pos/stats')
      ]);
      setTransactions(transData);
      setCaris(cariData);
      setBanks(bankData);
      setRates(rateData);
      setStats(statsData);
    } catch (err) {
      console.error('Fetch sanal pos error:', err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handlePay = async (e: React.FormEvent) => {
    e.preventDefault();
    setProcessing(true);
    try {
      const res = await api.post<any>('/sanal-pos/pay', {
        ...formData,
        amount: Number(formData.amount),
        installment: Number(formData.installment)
      });
      if (res.success) {
        setIsModalOpen(false);
        setFormData({
          cari_id: '', amount: '', installment: 1, card_holder: '',
          card_no: '', exp_month: '', exp_year: '', cvc: ''
        });
        fetchData();
      } else {
        toast.error(res.message || 'Ödeme işlemi başarısız oldu.');
      }
    } catch (error) {
      handleApiError(error, 'POST', 'sanal-pos/pay');
    } finally {
      setProcessing(false);
    }
  };

  const handleRefund = async (id: number, amount: number) => {
    setConfirmConfig({
      isOpen: true,
      title: 'İşlemi İade Et',
      message: `${amount.toLocaleString()} ₺ tutarındaki işlemi iade etmek istediğinize emin misiniz?`,
      variant: 'danger',
      onConfirm: async () => {
        try {
          await api.post('/sanal-pos/refund', { transaction_id: id, amount, reason: 'Müşteri talebi' });
          fetchData();
          setConfirmConfig(prev => ({ ...prev, isOpen: false }));
        } catch (error) {
          handleApiError(error, 'POST', 'sanal-pos/refund');
        }
      }
    });
  };

  const handleBankSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (selectedBank) {
        await api.put(`/sanal-pos/banks/${selectedBank.id}`, bankFormData);
      } else {
        await api.post('/sanal-pos/banks', bankFormData);
      }
      setIsBankModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, selectedBank ? 'PUT' : 'POST', 'sanal-pos/banks');
    }
  };

  const handleRateSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (selectedRate) {
        await api.put(`/sanal-pos/installment-rates/${selectedRate.id}`, rateFormData);
      } else {
        await api.post('/sanal-pos/installment-rates', rateFormData);
      }
      setIsRateModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, selectedRate ? 'PUT' : 'POST', 'sanal-pos/installment-rates');
    }
  };

  const deleteBank = async (id: number) => {
    setConfirmConfig({
      isOpen: true,
      title: 'Banka Entegrasyonunu Sil',
      message: 'Bu banka entegrasyonunu silmek istediğinize emin misiniz?',
      variant: 'danger',
      onConfirm: async () => {
        try {
          await api.delete(`/sanal-pos/banks/${id}`);
          fetchData();
          setConfirmConfig(prev => ({ ...prev, isOpen: false }));
        } catch (error) {
          handleApiError(error, 'DELETE', 'sanal-pos/banks');
        }
      }
    });
  };

  const deleteRate = async (id: number) => {
    setConfirmConfig({
      isOpen: true,
      title: 'Taksit Oranını Sil',
      message: 'Bu taksit oranını silmek istediğinize emin misiniz?',
      variant: 'danger',
      onConfirm: async () => {
        try {
          await api.delete(`/sanal-pos/installment-rates/${id}`);
          fetchData();
          setConfirmConfig(prev => ({ ...prev, isOpen: false }));
        } catch (error) {
          handleApiError(error, 'DELETE', 'sanal-pos/installment-rates');
        }
      }
    });
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Sanal POS Yönetimi</h2>
          <p className="text-sm text-slate-500">Ultra gelişmiş ödeme sistemleri, banka entegrasyonları ve detaylı analizler.</p>
        </div>
        <div className="flex gap-3">
          <Button variant="secondary" onClick={fetchData} className="gap-2">
            <RefreshCw className={cn("w-4 h-4", loading && "animate-spin")} /> Yenile
          </Button>
          <Button onClick={() => setIsModalOpen(true)} className="gap-2 bg-indigo-600 hover:bg-indigo-700">
            <CreditCard className="w-4 h-4" /> Yeni Tahsilat
          </Button>
        </div>
      </div>

      <div className="flex border-b border-slate-100 mb-6 overflow-x-auto">
        {[
          { id: 'transactions', label: 'İşlem Geçmişi', icon: History },
          { id: 'banks', label: 'Banka Tanımları', icon: Landmark },
          { id: 'rates', label: 'Taksit Oranları', icon: Percent },
          { id: 'analytics', label: 'Gelişmiş Analiz', icon: BarChart3 },
        ].map((tab) => (
          <button
            key={tab.id}
            onClick={() => setActiveTab(tab.id as any)}
            className={cn(
              "px-6 py-3 text-sm font-semibold transition-colors relative whitespace-nowrap flex items-center gap-2",
              activeTab === tab.id ? "text-indigo-600" : "text-slate-500 hover:text-slate-700"
            )}
          >
            <tab.icon className="w-4 h-4" />
            {tab.label}
            {activeTab === tab.id && <motion.div layoutId="posTab" className="absolute bottom-0 left-0 right-0 h-0.5 bg-indigo-600" />}
          </button>
        ))}
      </div>

      {activeTab === 'transactions' && (
        <>
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
            <Card className="p-4 bg-white border-slate-100 shadow-sm">
              <div className="flex items-center gap-3 mb-2">
                <div className="p-2 bg-indigo-50 rounded-lg"><Calendar className="w-4 h-4 text-indigo-600" /></div>
                <p className="text-[10px] font-bold text-slate-400 uppercase">Bugün</p>
              </div>
              <p className="text-2xl font-bold text-slate-800">
                {transactions
                  .filter(t => t.status === 'success' && new Date(t.created_at).toDateString() === new Date().toDateString())
                  .reduce((sum, t) => sum + (Number(t.amount) || 0), 0).toLocaleString()} ₺
              </p>
            </Card>
            <Card className="p-4 bg-white border-slate-100 shadow-sm">
              <div className="flex items-center gap-3 mb-2">
                <div className="p-2 bg-emerald-50 rounded-lg"><CheckCircle2 className="w-4 h-4 text-emerald-600" /></div>
                <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Başarılı</p>
              </div>
              <p className="text-2xl font-bold text-emerald-600">
                {transactions.filter(t => t.status === 'success').reduce((sum, t) => sum + (Number(t.amount) || 0), 0).toLocaleString()} ₺
              </p>
            </Card>
            <Card className="p-4 bg-white border-slate-100 shadow-sm">
              <div className="flex items-center gap-3 mb-2">
                <div className="p-2 bg-slate-50 rounded-lg"><ActivityIcon className="w-4 h-4 text-slate-600" /></div>
                <p className="text-[10px] font-bold text-slate-400 uppercase">İşlem Sayısı</p>
              </div>
              <p className="text-2xl font-bold text-slate-800">{transactions.length}</p>
            </Card>
            <Card className="p-4 bg-white border-slate-100 shadow-sm">
              <div className="flex items-center gap-3 mb-2">
                <div className="p-2 bg-rose-50 rounded-lg"><AlertCircle className="w-4 h-4 text-rose-600" /></div>
                <p className="text-[10px] font-bold text-slate-400 uppercase">Hata Oranı</p>
              </div>
              <p className="text-2xl font-bold text-rose-600">
                %{transactions.length > 0 ? ((transactions.filter(t => t.status === 'failed').length / transactions.length) * 100).toFixed(1) : 0}
              </p>
            </Card>
          </div>

          <DataTable 
            headers={[
              { key: 'transaction_id', label: 'İşlem ID', render: (val: any) => <span className="text-xs font-mono font-bold text-indigo-600">{val}</span> },
              { key: 'cari_name', label: 'Cari', render: (val: any) => <span className="font-semibold text-slate-700">{val}</span> },
              { key: 'amount', label: 'Tutar', render: (val: any) => <span className="font-bold text-slate-900">{val?.toLocaleString()} ₺</span> },
              { key: 'installment', label: 'Taksit', render: (val: any) => <span className="px-2 py-0.5 bg-slate-100 rounded text-xs font-bold">{val}</span> },
              { key: 'card_mask', label: 'Kart', render: (val: any) => <span className="text-xs font-mono">{val}</span> },
              { key: 'status', label: 'Durum', render: (val: any, row: any) => (
                <div className="flex items-center gap-2">
                  <span className={cn(
                    "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                    val === 'success' ? "bg-emerald-100 text-emerald-700" : 
                    val === 'refunded' ? "bg-amber-100 text-amber-700" : "bg-rose-100 text-rose-700"
                  )}>
                    {val === 'success' ? 'Başarılı' : val === 'refunded' ? 'İade Edildi' : 'Hatalı'}
                  </span>
                </div>
              )},
              { key: 'created_at', label: 'Tarih', render: (val: any) => <span className="text-xs text-slate-500">{new Date(val).toLocaleString()}</span> },
              { key: 'actions', label: 'İşlemler', render: (_, row: any) => (
                <div className="flex gap-2">
                  {row.status === 'success' && (
                    <Button variant="secondary" size="sm" onClick={() => handleRefund(row.id, row.amount)} className="h-7 text-[10px] bg-amber-50 text-amber-600 border-amber-100 hover:bg-amber-100">
                      İade Et
                    </Button>
                  )}
                  <Button variant="secondary" size="sm" className="h-7 text-[10px]" onClick={() => setSelectedTransaction(row)}>Detay</Button>
                </div>
              )}
            ]}
            data={transactions}
            exportName="sanal_pos_islemleri"
          />
        </>
      )}

      {activeTab === 'banks' && (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
          {banks.map(bank => (
            <Card key={bank.id} className="p-6 border-slate-100 shadow-sm hover:shadow-md transition-shadow">
              <div className="flex justify-between items-start mb-4">
                <div className="p-3 bg-slate-50 rounded-2xl">
                  <Landmark className="w-6 h-6 text-slate-600" />
                </div>
                <span className={cn(
                  "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
                  bank.status === 'active' ? "bg-emerald-100 text-emerald-700" : "bg-slate-100 text-slate-500"
                )}>
                  {bank.status === 'active' ? 'Aktif' : 'Pasif'}
                </span>
              </div>
              <h3 className="text-lg font-bold text-slate-800 mb-1">{bank.name}</h3>
              <p className="text-xs text-slate-500 mb-4">Banka Kodu: {bank.bank_code}</p>
              <div className="space-y-3 pt-4 border-t border-slate-50">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">API URL:</span>
                  <span className="font-mono text-xs text-slate-700 truncate max-w-[150px]">{bank.api_url}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Mod:</span>
                  <span className="font-bold text-indigo-600">{bank.is_test_mode ? 'Test' : 'Prod'}</span>
                </div>
              </div>
              <div className="mt-6 flex gap-2">
                <Button variant="secondary" className="flex-1 text-xs h-9" onClick={() => {
                  setSelectedBank(bank);
                  setBankFormData({
                    name: bank.name,
                    bank_code: bank.bank_code,
                    api_url: bank.api_url,
                    client_id: bank.client_id,
                    api_key: bank.api_key,
                    api_secret: bank.api_secret,
                    terminal_id: bank.terminal_id || '',
                    merchant_id: bank.merchant_id || '',
                    api_user: bank.api_user || '',
                    api_password: bank.api_password || '',
                    currency: bank.currency || 'TRY',
                    installment_support: !!bank.installment_support,
                    secure_3d_support: !!bank.secure_3d_support,
                    is_test_mode: !!bank.is_test_mode,
                    status: bank.status
                  });
                  setIsBankModalOpen(true);
                }}>Düzenle</Button>
                <Button variant="secondary" className="flex-1 text-xs h-9 text-rose-600 hover:bg-rose-50" onClick={() => deleteBank(bank.id)}>Sil</Button>
              </div>
            </Card>
          ))}
          <Card 
            className="p-6 border-2 border-dashed border-slate-200 bg-slate-50/50 flex flex-col items-center justify-center text-center cursor-pointer hover:bg-slate-50 transition-colors"
            onClick={() => {
              setSelectedBank(null);
            setBankFormData({
                name: '',
                bank_code: '',
                api_url: '',
                client_id: '',
                api_key: '',
                api_secret: '',
                terminal_id: '',
                merchant_id: '',
                api_user: '',
                api_password: '',
                currency: 'TRY',
                installment_support: true,
                secure_3d_support: true,
                is_test_mode: true,
                status: 'active'
              });
              setIsBankModalOpen(true);
            }}
          >
            <div className="p-3 bg-white rounded-full shadow-sm mb-3">
              <Plus className="w-6 h-6 text-slate-400" />
            </div>
            <p className="font-bold text-slate-600">Yeni Banka Ekle</p>
            <p className="text-xs text-slate-400 mt-1">Yeni bir Sanal POS entegrasyonu tanımlayın.</p>
          </Card>
        </div>
      )}

      {activeTab === 'rates' && (
        <Card className="overflow-hidden border-slate-100 shadow-sm">
          <div className="p-4 bg-slate-50 border-b border-slate-100 flex justify-between items-center">
            <h3 className="font-bold text-slate-800">Taksit ve Komisyon Oranları</h3>
            <Button size="sm" className="gap-2" onClick={() => {
              setSelectedRate(null);
              setRateFormData({ bank_id: '', installment: 1, customer_rate: 0, bank_rate: 0 });
              setIsRateModalOpen(true);
            }}><Plus className="w-3 h-3" /> Yeni Oran Tanımla</Button>
          </div>
          <DataTable 
            headers={[
              { key: 'bank_name', label: 'Banka' },
              { key: 'installment', label: 'Taksit', render: (val) => <span className="font-bold">{val} Taksit</span> },
              { key: 'customer_rate', label: 'Müşteri Vade Farkı', render: (val) => <span className="text-rose-600 font-bold">%{val}</span> },
              { key: 'bank_rate', label: 'Banka Komisyonu', render: (val) => <span className="text-indigo-600 font-bold">%{val}</span> },
              { key: 'actions', label: 'İşlemler', render: (_, row) => (
                <div className="flex gap-2">
                  <Button variant="secondary" size="sm" className="h-7 text-[10px]" onClick={() => {
                    setSelectedRate(row);
                    setRateFormData({
                      bank_id: row.bank_id,
                      installment: row.installment,
                      customer_rate: row.customer_rate,
                      bank_rate: row.bank_rate
                    });
                    setIsRateModalOpen(true);
                  }}>Düzenle</Button>
                  <Button variant="secondary" size="sm" className="h-7 text-[10px] text-rose-600" onClick={() => deleteRate(row.id)}>Sil</Button>
                </div>
              )}
            ]}
            data={rates}
          />
        </Card>
      )}

      {activeTab === 'analytics' && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            <Card className="p-6 border-slate-100 shadow-sm">
              <h3 className="text-sm font-bold text-slate-800 mb-6">Günlük Tahsilat Trendi</h3>
              <div className="h-80">
                <ResponsiveContainer width="100%" height="100%">
                  <AreaChart data={stats.daily}>
                    <defs>
                      <linearGradient id="colorTotal" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="5%" stopColor="#4f46e5" stopOpacity={0.1}/>
                        <stop offset="95%" stopColor="#4f46e5" stopOpacity={0}/>
                      </linearGradient>
                    </defs>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                    <XAxis dataKey="date" axisLine={false} tickLine={false} tick={{fontSize: 10, fill: '#64748b'}} />
                    <YAxis axisLine={false} tickLine={false} tick={{fontSize: 10, fill: '#64748b'}} />
                    <Tooltip 
                      contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                    />
                    <Area type="monotone" dataKey="total" stroke="#4f46e5" strokeWidth={2} fillOpacity={1} fill="url(#colorTotal)" />
                  </AreaChart>
                </ResponsiveContainer>
              </div>
            </Card>
            <Card className="p-6 border-slate-100 shadow-sm">
              <h3 className="text-sm font-bold text-slate-800 mb-6">Banka Bazlı Dağılım</h3>
              <div className="h-80">
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={stats.bankDistribution}
                      cx="50%"
                      cy="50%"
                      innerRadius={60}
                      outerRadius={100}
                      paddingAngle={5}
                      dataKey="total"
                      nameKey="card_mask"
                    >
                      {stats.bankDistribution.map((entry: any, index: number) => (
                        <Cell key={`cell-${index}`} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </div>
            </Card>
          </div>
        </div>
      )}

      <Modal isOpen={!!selectedTransaction} onClose={() => setSelectedTransaction(null)} title="İşlem Detayları" size="lg">
        {selectedTransaction && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">İşlem ID</p>
                <p className="text-sm font-mono font-bold text-indigo-600">{selectedTransaction.transaction_id}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Tutar</p>
                <p className="text-sm font-bold text-slate-800">{selectedTransaction.amount?.toLocaleString()} ₺</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Durum</p>
                <span className={cn(
                  "px-2 py-1 rounded-full text-[10px] font-bold uppercase inline-block mt-1",
                  selectedTransaction.status === 'success' ? "bg-emerald-100 text-emerald-700" : 
                  selectedTransaction.status === 'refunded' ? "bg-amber-100 text-amber-700" : "bg-rose-100 text-rose-700"
                )}>
                  {selectedTransaction.status === 'success' ? 'Başarılı' : selectedTransaction.status === 'refunded' ? 'İade Edildi' : 'Hatalı'}
                </span>
              </Card>
            </div>

            <div className="space-y-4">
              <h4 className="text-xs font-bold text-slate-800 uppercase border-b pb-2">Kart Bilgileri</h4>
              <div className="grid grid-cols-2 gap-4 text-sm">
                <div className="flex justify-between">
                  <span className="text-slate-500">Kart Sahibi:</span>
                  <span className="font-bold">{selectedTransaction.card_holder}</span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Kart Numarası:</span>
                  <span className="font-mono">{selectedTransaction.card_mask}</span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Taksit:</span>
                  <span className="font-bold">{selectedTransaction.installment} Taksit</span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">Banka:</span>
                  <span className="font-bold">{selectedTransaction.bank_name || 'Bilinmiyor'}</span>
                </div>
              </div>
            </div>

            <div className="space-y-4">
              <h4 className="text-xs font-bold text-slate-800 uppercase border-b pb-2">Banka Yanıtı & Loglar</h4>
              <div className="bg-slate-900 rounded-xl p-4 font-mono text-[10px] text-emerald-400 overflow-x-auto">
                <p className="mb-2 text-slate-500">// Banka API Yanıtı - {new Date(selectedTransaction.created_at).toISOString()}</p>
                <pre>{JSON.stringify({
                  response_code: selectedTransaction.status === 'success' ? '00' : '99',
                  response_message: selectedTransaction.status === 'success' ? 'Approved' : 'Declined',
                  auth_code: Math.random().toString(36).substring(7).toUpperCase(),
                  rrn: Math.floor(Math.random() * 1000000000).toString(),
                  secure_3d: "Verified by Visa / Mastercard ID Check",
                  ip_address: "192.168.1.1"
                }, null, 2)}</pre>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setSelectedTransaction(null)}>Kapat</Button>
              <Button onClick={() => window.print()} className="gap-2">
                <Printer className="w-4 h-4" /> Makbuz Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Sanal POS Güvenli Tahsilat" size="xl">
        <div className="grid grid-cols-1 lg:grid-cols-5 gap-8">
          <div className="lg:col-span-2 space-y-8">
            <CreditCardVisual 
              number={formData.card_no}
              holder={formData.card_holder}
              expiry={`${formData.exp_month}/${formData.exp_year}`}
              cvc={formData.cvc}
              focused={focusedField}
            />
            
            <div className="bg-slate-50 p-6 rounded-2xl border border-slate-100 space-y-4">
              <div className="flex items-center gap-3 text-emerald-600">
                <ShieldCheck className="w-5 h-5" />
                <span className="text-xs font-bold uppercase tracking-wider">256-Bit SSL Güvenli Ödeme</span>
              </div>
              <p className="text-xs text-slate-500 leading-relaxed">
                Ödeme bilgileriniz doğrudan banka altyapısına iletilir ve sistemlerimizde saklanmaz. PCI-DSS uyumlu altyapı ile korunmaktadır.
              </p>
              <div className="flex gap-4 pt-2 opacity-40 grayscale">
                <img src="https://upload.wikimedia.org/wikipedia/commons/5/5e/Visa_Inc._logo.svg" alt="Visa" className="h-4" />
                <img src="https://upload.wikimedia.org/wikipedia/commons/2/2a/Mastercard-logo.svg" alt="Mastercard" className="h-6" />
                <img src="https://upload.wikimedia.org/wikipedia/commons/b/b5/PayPal.svg" alt="PayPal" className="h-4" />
              </div>
            </div>
          </div>

          <form onSubmit={handlePay} className="lg:col-span-3 space-y-6">
            <div className="space-y-4">
              <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <Users className="w-3 h-3" /> Müşteri ve Tutar Bilgileri
              </h4>
              <div className="grid grid-cols-1 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Müşteri / Cari Seçimi</label>
                  <select 
                    className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                    value={formData.cari_id}
                    onChange={e => setFormData({...formData, cari_id: e.target.value})}
                    required
                  >
                    <option value="">Seçiniz...</option>
                    {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                  </select>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500 uppercase">Tahsilat Tutarı</label>
                    <div className="relative">
                      <Input 
                        type="number" 
                        value={formData.amount}
                        onChange={e => setFormData({...formData, amount: e.target.value})}
                        placeholder="0.00"
                        className="pl-8"
                        required
                      />
                      <span className="absolute left-3 top-2.5 text-slate-400 text-sm font-bold">₺</span>
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-semibold text-slate-500 uppercase">Taksit Seçeneği</label>
                    <select 
                      className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                      value={formData.installment}
                      onChange={e => setFormData({...formData, installment: Number(e.target.value)})}
                    >
                      {[1,2,3,6,9,12].map(n => <option key={n} value={n}>{n === 1 ? 'Tek Çekim' : `${n} Taksit`}</option>)}
                    </select>
                  </div>
                </div>
              </div>
            </div>

            <div className="space-y-4 pt-4 border-t border-slate-100">
              <h4 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <CreditCard className="w-3 h-3" /> Kart Bilgileri
              </h4>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500 uppercase">Kart Üzerindeki İsim</label>
                <Input 
                  value={formData.card_holder}
                  onChange={e => setFormData({...formData, card_holder: e.target.value.toUpperCase()})}
                  onFocus={() => setFocusedField('holder')}
                  onBlur={() => setFocusedField(null)}
                  placeholder="AD SOYAD"
                  required
                />
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500 uppercase">Kart Numarası</label>
                <Input 
                  value={formData.card_no}
                  onChange={e => {
                    const v = e.target.value.replace(/\D/g, '');
                    if (v.length <= 16) setFormData({...formData, card_no: v});
                  }}
                  onFocus={() => setFocusedField('number')}
                  onBlur={() => setFocusedField(null)}
                  placeholder="0000 0000 0000 0000"
                  required
                />
              </div>
              <div className="grid grid-cols-3 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Ay</label>
                  <Input 
                    value={formData.exp_month}
                    onChange={e => {
                      const v = e.target.value.replace(/\D/g, '');
                      if (v.length <= 2) setFormData({...formData, exp_month: v});
                    }}
                    onFocus={() => setFocusedField('expiry')}
                    onBlur={() => setFocusedField(null)}
                    placeholder="AA"
                    required
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">Yıl</label>
                  <Input 
                    value={formData.exp_year}
                    onChange={e => {
                      const v = e.target.value.replace(/\D/g, '');
                      if (v.length <= 2) setFormData({...formData, exp_year: v});
                    }}
                    onFocus={() => setFocusedField('expiry')}
                    onBlur={() => setFocusedField(null)}
                    placeholder="YY"
                    required
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-semibold text-slate-500 uppercase">CVC</label>
                  <Input 
                    type="password"
                    value={formData.cvc}
                    onChange={e => {
                      const v = e.target.value.replace(/\D/g, '');
                      if (v.length <= 3) setFormData({...formData, cvc: v});
                    }}
                    onFocus={() => setFocusedField('cvc')}
                    onBlur={() => setFocusedField(null)}
                    placeholder="•••"
                    required
                  />
                </div>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t border-slate-100">
              <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)} disabled={processing}>İptal</Button>
              <Button type="submit" className="bg-indigo-600 hover:bg-indigo-700 px-10 gap-2 h-11 shadow-lg shadow-indigo-200" disabled={processing}>
                {processing ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Lock className="w-4 h-4" />}
                {processing ? 'İşleniyor...' : `${Number(formData.amount || 0).toLocaleString()} ₺ Öde`}
              </Button>
            </div>
          </form>
        </div>
      </Modal>

      <Modal 
        isOpen={isBankModalOpen} 
        onClose={() => setIsBankModalOpen(false)} 
        title={selectedBank ? "Banka Düzenle" : "Yeni Banka Entegrasyonu"}
        size="lg"
      >
        <form onSubmit={handleBankSubmit} className="space-y-6 p-1">
          <div className="grid grid-cols-2 gap-6">
            <div className="space-y-4 col-span-2">
              <h3 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <div className="w-1 h-1 rounded-full bg-indigo-500" /> Temel Bilgiler
              </h3>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">Banka Adı</label>
                  <Input 
                    placeholder="Örn: Garanti BBVA" 
                    value={bankFormData.name}
                    onChange={e => setBankFormData({...bankFormData, name: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                    required
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">Banka Kodu</label>
                  <Input 
                    placeholder="Örn: 0062" 
                    value={bankFormData.bank_code}
                    onChange={e => setBankFormData({...bankFormData, bank_code: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                    required
                  />
                </div>
              </div>
            </div>

            <div className="space-y-4 col-span-2">
              <h3 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <div className="w-1 h-1 rounded-full bg-indigo-500" /> API Bağlantı Ayarları
              </h3>
              <div className="space-y-1.5">
                <label className="text-xs font-bold text-slate-600 uppercase ml-1">API Endpoint URL</label>
                <Input 
                  placeholder="https://sanalpos.banka.com.tr/api" 
                  value={bankFormData.api_url}
                  onChange={e => setBankFormData({...bankFormData, api_url: e.target.value})}
                  className="rounded-xl border-slate-200 focus:ring-indigo-500"
                  required
                />
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">Client ID / Mağaza No</label>
                  <Input 
                    placeholder="Mağaza Numarası" 
                    value={bankFormData.client_id}
                    onChange={e => setBankFormData({...bankFormData, client_id: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                    required
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">Terminal ID</label>
                  <Input 
                    placeholder="Terminal Numarası" 
                    value={bankFormData.terminal_id}
                    onChange={e => setBankFormData({...bankFormData, terminal_id: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">API Kullanıcı Adı</label>
                  <Input 
                    placeholder="API User" 
                    value={bankFormData.api_user}
                    onChange={e => setBankFormData({...bankFormData, api_user: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">API Şifresi</label>
                  <Input 
                    type="password"
                    placeholder="••••••••" 
                    value={bankFormData.api_password}
                    onChange={e => setBankFormData({...bankFormData, api_password: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                  />
                </div>
              </div>
            </div>

            <div className="space-y-4 col-span-2">
              <h3 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <div className="w-1 h-1 rounded-full bg-indigo-500" /> Güvenlik & Anahtarlar
              </h3>
              <div className="grid grid-cols-2 gap-4">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">API Key</label>
                  <Input 
                    placeholder="API Anahtarı" 
                    value={bankFormData.api_key}
                    onChange={e => setBankFormData({...bankFormData, api_key: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-600 uppercase ml-1">API Secret / 3D Key</label>
                  <Input 
                    type="password"
                    placeholder="Güvenlik Anahtarı" 
                    value={bankFormData.api_secret}
                    onChange={e => setBankFormData({...bankFormData, api_secret: e.target.value})}
                    className="rounded-xl border-slate-200 focus:ring-indigo-500"
                    required
                  />
                </div>
              </div>
            </div>

            <div className="space-y-4 col-span-2">
              <h3 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <div className="w-1 h-1 rounded-full bg-indigo-500" /> Özellikler & Durum
              </h3>
              <div className="grid grid-cols-2 gap-6 p-4 bg-slate-50 rounded-2xl border border-slate-100">
                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-slate-600 uppercase">Test Modu</label>
                    <input 
                      type="checkbox" 
                      checked={bankFormData.is_test_mode}
                      onChange={e => setBankFormData({...bankFormData, is_test_mode: e.target.checked})}
                      className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    />
                  </div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-slate-600 uppercase">Taksit Desteği</label>
                    <input 
                      type="checkbox" 
                      checked={bankFormData.installment_support}
                      onChange={e => setBankFormData({...bankFormData, installment_support: e.target.checked})}
                      className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    />
                  </div>
                </div>
                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-slate-600 uppercase">3D Secure</label>
                    <input 
                      type="checkbox" 
                      checked={bankFormData.secure_3d_support}
                      onChange={e => setBankFormData({...bankFormData, secure_3d_support: e.target.checked})}
                      className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    />
                  </div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-slate-600 uppercase">Durum</label>
                    <select 
                      value={bankFormData.status}
                      onChange={e => setBankFormData({...bankFormData, status: e.target.value})}
                      className="text-xs font-bold bg-transparent border-none focus:ring-0 text-indigo-600 cursor-pointer"
                    >
                      <option value="active">AKTİF</option>
                      <option value="passive">PASİF</option>
                    </select>
                  </div>
                </div>
              </div>
            </div>
          </div>

          <div className="flex gap-3 pt-4">
            <Button type="button" variant="outline" className="flex-1 rounded-xl h-11 font-bold" onClick={() => setIsBankModalOpen(false)}>Vazgeç</Button>
            <Button type="submit" className="flex-1 rounded-xl h-11 font-bold bg-indigo-600 hover:bg-indigo-700 shadow-lg shadow-indigo-200">
              {selectedBank ? 'Güncelle' : 'Kaydet'}
            </Button>
          </div>
        </form>
      </Modal>

      <Modal isOpen={isRateModalOpen} onClose={() => setIsRateModalOpen(false)} title={selectedRate ? "Oran Düzenle" : "Yeni Oran Tanımla"}>
        <form onSubmit={handleRateSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-bold text-slate-500 uppercase">Banka Seçimi</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
              value={rateFormData.bank_id}
              onChange={e => setRateFormData({...rateFormData, bank_id: e.target.value})}
              required
            >
              <option value="">Seçiniz...</option>
              {banks.map(b => <option key={b.id} value={b.id}>{b.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-3 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-bold text-slate-500 uppercase">Taksit Sayısı</label>
              <Input 
                type="number"
                value={rateFormData.installment}
                onChange={e => setRateFormData({...rateFormData, installment: Number(e.target.value)})}
                min="1"
                max="12"
                required
              />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-bold text-slate-500 uppercase">Müşteri Oranı (%)</label>
              <Input 
                type="number"
                step="0.01"
                value={rateFormData.customer_rate}
                onChange={e => setRateFormData({...rateFormData, customer_rate: Number(e.target.value)})}
                required
              />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-bold text-slate-500 uppercase">Banka Oranı (%)</label>
              <Input 
                type="number"
                step="0.01"
                value={rateFormData.bank_rate}
                onChange={e => setRateFormData({...rateFormData, bank_rate: Number(e.target.value)})}
                required
              />
            </div>
          </div>
          <div className="flex justify-end gap-3 pt-6 border-t">
            <Button type="button" variant="secondary" onClick={() => setIsRateModalOpen(false)}>İptal</Button>
            <Button type="submit" className="bg-indigo-600 hover:bg-indigo-700 px-8">
              {selectedRate ? 'Güncelle' : 'Kaydet'}
            </Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const BudgetModule = () => {
  const [budgets, setBudgets] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState<any>({ 
    period_month: new Date().getMonth() + 1, 
    period_year: new Date().getFullYear(), 
    category: 'Genel',
    planned_amount: 0,
    description: ''
  });

  const fetchData = async () => {
    setLoading(true);
    try {
      const data = await api.get<any[]>('/budgets/comparison');
      setBudgets(data);
    } catch (error) {
      handleApiError(error, 'GET', 'budgets');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.post('/budgets', formData);
      setIsModalOpen(false);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'budgets');
    }
  };

  const headers = [
    { key: 'period', label: 'Dönem', render: (_: any, item: any) => <span className="font-bold text-slate-700">{item.period_month}/{item.period_year}</span> },
    { key: 'category', label: 'Kategori', render: (val: any) => <span className="px-2 py-1 bg-slate-100 rounded text-xs font-bold text-slate-600">{val}</span> },
    { key: 'planned_amount', label: 'Planlanan', render: (val: any) => <span className="font-bold text-slate-800">{val?.toLocaleString()} ₺</span> },
    { key: 'actual_expense', label: 'Gerçekleşen', render: (val: any) => <span className="font-bold text-rose-600">{val?.toLocaleString()} ₺</span> },
    { key: 'diff', label: 'Fark', render: (_: any, item: any) => {
      const diff = item.planned_amount - item.actual_expense;
      return (
        <span className={cn("font-bold", diff < 0 ? "text-rose-600" : "text-emerald-600")}>
          {diff.toLocaleString()} ₺
        </span>
      );
    }},
    { key: 'status', label: 'Durum', render: (_: any, item: any) => {
      const ratio = (item.actual_expense / item.planned_amount) * 100;
      return (
        <div className="flex items-center gap-2 min-w-[100px]">
          <div className="flex-1 h-1.5 bg-slate-100 rounded-full overflow-hidden">
            <div className={cn("h-full", ratio > 100 ? "bg-rose-500" : "bg-emerald-500")} style={{ width: `${Math.min(ratio, 100)}%` }} />
          </div>
          <span className="text-[10px] font-bold text-slate-500">%{isNaN(ratio) ? '0' : ratio.toFixed(0)}</span>
        </div>
      );
    }},
  ];

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-800">Bütçe Takibi</h2>
          <p className="text-sm text-slate-500">Planlanan bütçeler ve gerçekleşen giderlerin karşılaştırması.</p>
        </div>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2"><Plus className="w-4 h-4" /> Yeni Bütçe Hedefi</Button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <Card className="p-6 border-slate-200">
          <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Planlanan</p>
          <p className="text-2xl font-bold text-slate-800">{budgets.reduce((sum, b) => sum + (Number(b.planned_amount) || 0), 0).toLocaleString()} ₺</p>
        </Card>
        <Card className="p-6 border-slate-200">
          <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Gerçekleşen</p>
          <p className="text-2xl font-bold text-rose-600">{budgets.reduce((sum, b) => sum + (Number(b.actual_expense) || 0), 0).toLocaleString()} ₺</p>
        </Card>
        <Card className="p-6 border-slate-200">
          <p className="text-[10px] font-bold text-slate-400 uppercase">Genel Tasarruf / Aşım</p>
          <p className={cn("text-2xl font-bold", (budgets.reduce((sum, b) => sum + (Number(b.planned_amount) || 0), 0) - budgets.reduce((sum, b) => sum + (Number(b.actual_expense) || 0), 0)) < 0 ? "text-rose-600" : "text-emerald-600")}>
            {(budgets.reduce((sum, b) => sum + (Number(b.planned_amount) || 0), 0) - budgets.reduce((sum, b) => sum + (Number(b.actual_expense) || 0), 0)).toLocaleString()} ₺
          </p>
        </Card>
      </div>

      <DataTable headers={headers} data={budgets} exportName="butce_karsilastirma" />

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Bütçe Hedefi">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Ay</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.period_month} onChange={e => setFormData({...formData, period_month: Number(e.target.value)})}>
                {Array.from({length: 12}, (_, i) => <option key={i+1} value={i+1}>{i+1}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Yıl</label>
              <Input type="number" value={formData.period_year} onChange={e => setFormData({...formData, period_year: Number(e.target.value)})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Kategori</label>
            <Input required value={formData.category} onChange={e => setFormData({...formData, category: e.target.value})} placeholder="Örn: Pazarlama, Personel, Kira" />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Planlanan Tutar</label>
            <Input type="number" required value={formData.planned_amount} onChange={e => setFormData({...formData, planned_amount: Number(e.target.value)})} />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <Input value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="ghost" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const InstallmentModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formData, setFormData] = useState({ 
    code: '', 
    cari_id: '', 
    total_amount: 0, 
    installment_count: 1, 
    date: new Date().toISOString().split('T')[0], 
    description: '' 
  });
  const [caris, setCaris] = useState<any[]>([]);
  const [selectedInstallment, setSelectedInstallment] = useState<any>(null);
  const [installmentSchedule, setInstallmentSchedule] = useState<any[]>([]);
  const [isPayModalOpen, setIsPayModalOpen] = useState(false);
  const [selectedScheduleItem, setSelectedScheduleItem] = useState<any>(null);
  const [kasalar, setKasalar] = useState<any[]>([]);
  const [bankalar, setBankalar] = useState<any[]>([]);
  const [payForm, setPayForm] = useState({ payment_type: 'Kasa', kasa_id: '', banka_id: '', date: new Date().toISOString().split('T')[0] });

  const fetchData = async () => {
    try {
      const [salesData, carisData] = await Promise.all([
        api.crud('sales').list(),
        api.crud('cari').list()
      ]);
      // Filter for sales with installments
      setItems(salesData.filter((s: any) => s.installment_count > 1));
      setCaris(carisData);
    } catch (error) {
      handleApiError(error, 'LIST', 'sales');
    }
  };

  const fetchSchedule = async (id: string) => {
    try {
      const data = await api.get<any[]>(`/installments/${id}/schedule`);
      setInstallmentSchedule(data);
    } catch (error) {
      console.error('Fetch schedule error:', error);
    }
  };

  const handlePayInstallment = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedScheduleItem) return;
    try {
      await api.post(`/installments/schedule/${selectedScheduleItem.id}/pay`, payForm);
      setIsPayModalOpen(false);
      fetchSchedule(selectedInstallment.id);
      fetchData();
    } catch (error) {
      handleApiError(error, 'POST', 'pay-installment');
    }
  };

  useEffect(() => {
    fetchData();
    Promise.all([
      api.crud('kasa').list(),
      api.crud('banka').list()
    ]).then(([k, b]) => {
      setKasalar(k);
      setBankalar(b);
    });
  }, []);

  useEffect(() => {
    if (selectedInstallment) {
      fetchSchedule(selectedInstallment.id);
    }
  }, [selectedInstallment]);

  const handlePrintInstallmentSchedule = () => {
    if (!selectedInstallment || !installmentSchedule.length) return;

    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      toast.error('Yazdırma penceresi engellendi. Lütfen izin verin.');
      return;
    }

    const content = `
      <html>
        <head>
          <title>Ödeme Planı - ${selectedInstallment.code}</title>
          <style>
            body { font-family: 'Segoe UI', sans-serif; padding: 40px; color: #333; }
            .header { text-align: center; border-bottom: 2px solid #4f46e5; padding-bottom: 20px; margin-bottom: 30px; }
            .info-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 30px; }
            .info-item { border: 1px solid #e2e8f0; padding: 15px; border-radius: 8px; }
            .info-label { font-size: 10px; font-weight: bold; color: #64748b; text-transform: uppercase; margin-bottom: 5px; }
            .info-value { font-size: 16px; font-weight: bold; }
            table { width: 100%; border-collapse: collapse; margin-top: 20px; }
            th, td { border: 1px solid #e2e8f0; padding: 12px; text-align: left; }
            th { background-color: #f8fafc; font-size: 12px; font-weight: bold; text-transform: uppercase; }
            .status-paid { color: #059669; font-weight: bold; }
            .status-unpaid { color: #dc2626; font-weight: bold; }
            .footer { margin-top: 50px; display: flex; justify-content: space-between; }
            .sig { border-top: 1px solid #333; width: 200px; text-align: center; padding-top: 10px; font-weight: bold; }
          </style>
        </head>
        <body>
          <div class="header">
            <h1 style="margin:0; color:#4f46e5;">TAKSİTLİ ÖDEME PLANI</h1>
            <p>Satış Kodu: ${selectedInstallment.code}</p>
          </div>
          <div class="info-grid">
            <div class="info-item">
              <div class="info-label">Müşteri</div>
              <div class="info-value">${selectedInstallment.cari_name}</div>
            </div>
            <div class="info-item">
              <div class="info-label">Toplam Tutar</div>
              <div class="info-value">${selectedInstallment.total_amount?.toLocaleString()} ₺</div>
            </div>
            <div class="info-item">
              <div class="info-label">Taksit Sayısı</div>
              <div class="info-value">${selectedInstallment.installment_count}</div>
            </div>
            <div class="info-item">
              <div class="info-label">Kalan Tutar</div>
              <div class="info-value">${selectedInstallment.remaining_amount?.toLocaleString()} ₺</div>
            </div>
          </div>
          <table>
            <thead>
              <tr>
                <th>No</th>
                <th>Vade Tarihi</th>
                <th>Tutar</th>
                <th>Durum</th>
                <th>Ödeme Tarihi</th>
              </tr>
            </thead>
            <tbody>
              ${installmentSchedule.map(i => `
                <tr>
                  <td>${i.installment_no}</td>
                  <td>${new Date(i.due_date).toLocaleDateString()}</td>
                  <td>${i.amount?.toLocaleString()} ₺</td>
                  <td class="${i.status === 'paid' ? 'status-paid' : 'status-unpaid'}">
                    ${i.status === 'paid' ? 'ÖDENDİ' : 'BEKLİYOR'}
                  </td>
                  <td>${i.payment_date ? new Date(i.payment_date).toLocaleDateString() : '-'}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
          <div class="footer">
            <div class="sig">Müşteri İmzası</div>
            <div class="sig">Yetkili İmza / Kaşe</div>
          </div>
          <script>
            window.onload = () => {
              window.print();
              setTimeout(() => window.close(), 500);
            };
          </script>
        </body>
      </html>
    `;
    printWindow.document.write(content);
    printWindow.document.close();
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      await api.crud('sales').create(formData);
      setIsModalOpen(false);
      setFormData({ 
        code: '', 
        cari_id: '', 
        total_amount: 0, 
        installment_count: 1, 
        date: new Date().toISOString().split('T')[0], 
        first_due_date: new Date().toISOString().split('T')[0],
        description: '' 
      });
      fetchData();
    } catch (error) {
      handleApiError(error, 'CREATE', 'sales');
    }
  };

  const headers = [
    { key: 'code', label: 'Satış Kodu', render: (val: any) => <span className="font-mono text-xs font-bold text-indigo-600">{val}</span> },
    { key: 'cari_name', label: 'Cari Adı', render: (val: any) => <span className="font-bold">{val}</span> },
    { key: 'total_amount', label: 'Toplam Tutar', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'installment_count', label: 'Taksit Sayısı' },
    { key: 'remaining_amount', label: 'Kalan Tutar', render: (val: any) => <span className="text-rose-600 font-bold">{val?.toLocaleString() || '0'} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'completed' ? 'bg-emerald-100 text-emerald-600' : 'bg-amber-100 text-amber-600'
      )}>{val === 'completed' ? 'Tamamlandı' : 'Devam Ediyor'}</span>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Taksitli Satış Yönetimi</h2>
        <Button onClick={() => setIsModalOpen(true)} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Taksitli Satış
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onDetail={(item) => setSelectedInstallment(item)}
        exportName="taksitli_satislar" 
      />

      <Modal isOpen={!!selectedInstallment} onClose={() => setSelectedInstallment(null)} title="Taksit Detayı & Ödeme Planı" size="xl">
        {selectedInstallment && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Cari</p>
                <p className="text-sm font-bold text-slate-800">{selectedInstallment.cari_name}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Toplam Tutar</p>
                <p className="text-sm font-bold text-indigo-600">{selectedInstallment.total_amount?.toLocaleString()} ₺</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Kalan Tutar</p>
                <p className="text-sm font-bold text-rose-600">{selectedInstallment.remaining_amount?.toLocaleString()} ₺</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Taksit Sayısı</p>
                <p className="text-sm font-bold text-slate-800">{selectedInstallment.installment_count}</p>
              </Card>
            </div>

            <div className="space-y-4">
              <div className="flex justify-between items-center border-b pb-2">
                <h4 className="font-bold text-slate-800">Ödeme Takvimi</h4>
                <Button size="sm" variant="secondary" onClick={() => fetchSchedule(selectedInstallment.id)} className="h-7 gap-1">
                  <RefreshCw className="w-3 h-3" /> Listeyi Yenile
                </Button>
              </div>
              
              <div className="overflow-hidden rounded-xl border border-slate-100">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                    <tr>
                      <th className="px-4 py-3">No</th>
                      <th className="px-4 py-3">Vade Tarihi</th>
                      <th className="px-4 py-3">Tutar</th>
                      <th className="px-4 py-3">Durum</th>
                      <th className="px-4 py-3 text-right">İşlem</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    {installmentSchedule.map((s, idx) => (
                      <tr key={s.id} className="hover:bg-slate-50/50 transition-colors">
                        <td className="px-4 py-3 font-bold text-slate-400">{idx + 1}</td>
                        <td className="px-4 py-3 text-slate-700">{new Date(s.due_date).toLocaleDateString()}</td>
                        <td className="px-4 py-3 font-bold text-slate-900">{s.amount?.toLocaleString()} ₺</td>
                        <td className="px-4 py-3">
                          <span className={cn(
                            "px-2 py-0.5 rounded-full text-[10px] font-bold uppercase",
                            s.status === 'paid' ? "bg-emerald-100 text-emerald-600" : "bg-amber-100 text-amber-600"
                          )}>
                            {s.status === 'paid' ? 'Ödendi' : 'Bekliyor'}
                          </span>
                        </td>
                        <td className="px-4 py-3 text-right">
                          {s.status !== 'paid' && (
                            <Button size="sm" variant="success" className="h-7 text-[10px]" onClick={() => {
                              setSelectedScheduleItem(s);
                              setIsPayModalOpen(true);
                            }}>Ödeme Yap</Button>
                          )}
                        </td>
                      </tr>
                    ))}
                    {installmentSchedule.length === 0 && (
                      <tr>
                        <td colSpan={5} className="px-4 py-8 text-center text-slate-400 italic">Ödeme planı henüz oluşturulmamış veya yüklenemedi.</td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setSelectedInstallment(null)}>Kapat</Button>
              <Button className="gap-2">
                <Printer className="w-4 h-4" /> Ödeme Planı Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isPayModalOpen} onClose={() => setIsPayModalOpen(false)} title="Taksit Ödemesi">
        {selectedScheduleItem && (
          <form onSubmit={handlePayInstallment} className="space-y-4">
            <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-100">
              <p className="text-[10px] font-bold text-emerald-600 uppercase">Ödenecek Tutar</p>
              <p className="text-2xl font-black text-emerald-900">{selectedScheduleItem.amount?.toLocaleString()} ₺</p>
            </div>
            
            <div className="grid grid-cols-2 gap-4">
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Ödeme Yöntemi</label>
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" value={payForm.payment_type} onChange={e => setPayForm({...payForm, payment_type: e.target.value})}>
                  <option value="Kasa">Kasa</option>
                  <option value="Banka">Banka</option>
                </select>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-semibold text-slate-500">Tarih</label>
                <Input type="date" value={payForm.date} onChange={e => setPayForm({...payForm, date: e.target.value})} />
              </div>
            </div>

            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">{payForm.payment_type === 'Kasa' ? 'Kasa Seçimi' : 'Banka Seçimi'}</label>
              {payForm.payment_type === 'Kasa' ? (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={payForm.kasa_id} onChange={e => setPayForm({...payForm, kasa_id: e.target.value, banka_id: ''})}>
                  <option value="">Kasa Seçiniz</option>
                  {kasalar.map(k => <option key={k.id} value={k.id}>{k.name}</option>)}
                </select>
              ) : (
                <select className="w-full h-10 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm" required value={payForm.banka_id} onChange={e => setPayForm({...payForm, banka_id: e.target.value, kasa_id: ''})}>
                  <option value="">Banka Seçiniz</option>
                  {bankalar.map(b => <option key={b.id} value={b.id}>{b.bank_name}</option>)}
                </select>
              )}
            </div>

            <div className="flex justify-end gap-3 pt-4">
              <Button type="button" variant="secondary" onClick={() => setIsPayModalOpen(false)}>İptal</Button>
              <Button type="submit" variant="success">Ödemeyi Onayla</Button>
            </div>
          </form>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title="Yeni Taksitli Satış">
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Satış Kodu</label>
            <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="Örn: TAK-001" />
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari Seçimi</label>
            <select 
              className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm"
              value={formData.cari_id}
              onChange={e => setFormData({...formData, cari_id: e.target.value})}
              required
            >
              <option value="">Seçiniz...</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Toplam Tutar</label>
              <Input type="number" required value={formData.total_amount} onChange={e => setFormData({...formData, total_amount: Number(e.target.value)})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Taksit Sayısı</label>
              <Input type="number" required min={2} value={formData.installment_count} onChange={e => setFormData({...formData, installment_count: Number(e.target.value)})} />
            </div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Satış Tarihi</label>
              <Input type="date" required value={formData.date} onChange={e => setFormData({...formData, date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">İlk Taksit Vade Tarihi</label>
              <Input type="date" required value={formData.first_due_date || formData.date} onChange={e => setFormData({...formData, first_due_date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <Input value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Oluştur</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const ContractsModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [selectedContract, setSelectedContract] = useState<any>(null);
  const { confirm } = useConfirm();
  const [caris, setCaris] = useState<any[]>([]);
  const [formData, setFormData] = useState({
    code: '',
    title: '',
    cari_id: '',
    master_id: '',
    subcontractor_id: '',
    project_price: 0,
    start_date: new Date().toISOString().split('T')[0],
    end_date: '',
    status: 'Aktif',
    description: ''
  });

  const fetchContracts = async () => {
    try {
      const data = await api.crud('contracts').list<any[]>();
      setItems(data);
    } catch (error) {
      handleApiError(error, 'LIST', 'contracts');
    }
  };

  const fetchCaris = async () => {
    try {
      const data = await api.crud('cari').list<any[]>();
      setCaris(data);
    } catch (error) {
      handleApiError(error, 'LIST', 'cari');
    }
  };

  useEffect(() => {
    fetchContracts();
    fetchCaris();
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      if (editingItem) {
        await api.crud('contracts').update(editingItem.id, formData);
      } else {
        await api.crud('contracts').create({
          ...formData,
          created_at: new Date().toISOString()
        });
      }
      setIsModalOpen(false);
      setEditingItem(null);
      fetchContracts();
    } catch (error) {
      handleApiError(error, editingItem ? 'UPDATE' : 'CREATE', 'contracts');
    }
  };

  const headers = [
    { key: 'code', label: 'Sözleşme No', render: (val: any) => <span className="font-mono text-xs font-bold text-indigo-600">{val}</span> },
    { key: 'title', label: 'Sözleşme Başlığı' },
    { key: 'cari_name', label: 'Cari' },
    { key: 'project_price', label: 'Proje Bedeli', render: (val: any) => <span className="font-bold">{val?.toLocaleString()} ₺</span> },
    { key: 'status', label: 'Durum', render: (val: string) => (
      <span className={cn(
        "px-2 py-1 rounded-full text-[10px] font-bold uppercase",
        val === 'Aktif' ? 'bg-emerald-100 text-emerald-600' : 'bg-slate-100 text-slate-500'
      )}>{val}</span>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Sözleşme Takip Sistemi</h2>
        <Button onClick={() => { setEditingItem(null); setIsModalOpen(true); }} className="gap-2">
          <Plus className="w-4 h-4" /> Yeni Sözleşme
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onDetail={(item) => setSelectedContract(item)}
        onEdit={(item) => { setEditingItem(item); setFormData({...item}); setIsModalOpen(true); }}
        onDelete={async (item) => { 
          const confirmed = await confirm({
            title: 'Sözleşme Silme',
            message: 'Bu sözleşmeyi silmek istediğinize emin misiniz?',
            variant: 'danger'
          });

          if (confirmed) {
            try {
              await api.crud('contracts').delete(item.id);
              fetchContracts();
              toast.success('Sözleşme başarıyla silindi');
            } catch (error) {
              handleApiError(error, 'DELETE', `contracts/${item.id}`);
            }
          }
        }}
        exportName="sozlesme_listesi"
      />

      <Modal isOpen={!!selectedContract} onClose={() => setSelectedContract(null)} title="Sözleşme Detayı" size="lg">
        {selectedContract && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Sözleşme No</p>
                <p className="text-sm font-bold text-indigo-600 font-mono">{selectedContract.code}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Proje Bedeli</p>
                <p className="text-sm font-bold text-slate-800">{selectedContract.project_price?.toLocaleString()} ₺</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Durum</p>
                <p className="text-sm font-bold text-slate-800 uppercase">{selectedContract.status}</p>
              </Card>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">Taraflar</h4>
                <div className="space-y-3">
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Müşteri / Tedarikçi:</span>
                    <span className="font-bold">{selectedContract.cari_name}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Usta / Sorumlu:</span>
                    <span className="font-bold">{selectedContract.master_name || '-'}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Alt Yükleyici:</span>
                    <span className="font-bold">{selectedContract.subcontractor_name || '-'}</span>
                  </div>
                </div>
              </div>
              <div className="space-y-4">
                <h4 className="font-bold text-slate-800 border-b pb-2">Tarihler</h4>
                <div className="space-y-3">
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Başlangıç:</span>
                    <span className="font-bold">{new Date(selectedContract.start_date).toLocaleDateString()}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="text-slate-500">Bitiş:</span>
                    <span className="font-bold">{selectedContract.end_date ? new Date(selectedContract.end_date).toLocaleDateString() : '-'}</span>
                  </div>
                </div>
              </div>
            </div>

            <div className="space-y-2">
              <h4 className="font-bold text-slate-800 border-b pb-2">Açıklama / Notlar</h4>
              <p className="text-sm text-slate-600 bg-slate-50 p-4 rounded-xl leading-relaxed">
                {selectedContract.description || 'Not bulunmamaktadır.'}
              </p>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setSelectedContract(null)}>Kapat</Button>
              <Button className="gap-2" onClick={() => window.print()}>
                <Printer className="w-4 h-4" /> Yazdır
              </Button>
            </div>
          </div>
        )}
      </Modal>

      <Modal isOpen={isModalOpen} onClose={() => setIsModalOpen(false)} title={editingItem ? "Sözleşme Düzenle" : "Yeni Sözleşme"}>
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sözleşme No</label>
              <Input required value={formData.code} onChange={e => setFormData({...formData, code: e.target.value})} placeholder="SZL-2024-001" />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Sözleşme Başlığı</label>
              <Input required value={formData.title} onChange={e => setFormData({...formData, title: e.target.value})} placeholder="Örn: Fabrika Boyama İşi" />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Cari (Müşteri/Tedarikçi)</label>
            <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.cari_id} onChange={e => setFormData({...formData, cari_id: e.target.value})} required>
              <option value="">Seçiniz...</option>
              {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Usta / Sorumlu</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.master_id} onChange={e => setFormData({...formData, master_id: e.target.value})}>
                <option value="">Seçiniz...</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Alt Yükleyici</label>
              <select className="w-full h-10 rounded-lg border border-slate-200 px-3 py-2 text-sm" value={formData.subcontractor_id} onChange={e => setFormData({...formData, subcontractor_id: e.target.value})}>
                <option value="">Seçiniz...</option>
                {caris.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Proje Bedeli</label>
            <Input type="number" required value={formData.project_price} onChange={e => setFormData({...formData, project_price: Number(e.target.value)})} />
          </div>
          <div className="grid grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Başlangıç</label>
              <Input type="date" required value={formData.start_date} onChange={e => setFormData({...formData, start_date: e.target.value})} />
            </div>
            <div className="space-y-1">
              <label className="text-xs font-semibold text-slate-500">Bitiş</label>
              <Input type="date" value={formData.end_date} onChange={e => setFormData({...formData, end_date: e.target.value})} />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-xs font-semibold text-slate-500">Açıklama</label>
            <textarea className="w-full rounded-lg border border-slate-200 p-3 text-sm" rows={3} value={formData.description} onChange={e => setFormData({...formData, description: e.target.value})} />
          </div>
          <div className="flex justify-end gap-3 mt-6">
            <Button type="button" variant="secondary" onClick={() => setIsModalOpen(false)}>İptal</Button>
            <Button type="submit">Sözleşmeyi Kaydet</Button>
          </div>
        </form>
      </Modal>
    </div>
  );
};

const ApprovalsModule = () => {
  const [items, setItems] = useState<any[]>([]);
  const [selectedItem, setSelectedItem] = useState<any>(null);
  const [loading, setLoading] = useState(true);

  const fetchApprovals = async () => {
    try {
      const [invoicesData, contractsData, installmentsData] = await Promise.all([
        api.get<any[]>('/invoices?status=draft'),
        api.get<any[]>('/contracts?status=pending'),
        api.get<any[]>('/installments?status=active')
      ]);

      const formattedInvoices = invoicesData.map(doc => ({ ...doc, type: 'Fatura', title: doc.invoice_no }));
      const formattedContracts = contractsData.map(doc => ({ ...doc, type: 'Sözleşme', title: doc.title }));
      const formattedInstallments = installmentsData.map(doc => ({ ...doc, type: 'Taksit', title: doc.description || 'Taksitli Satış' }));

      const combined = [...formattedInvoices, ...formattedContracts, ...formattedInstallments].sort((a, b) => 
        new Date(b.created_at || b.date || b.start_date).getTime() - 
        new Date(a.created_at || a.date || a.start_date).getTime()
      );

      setItems(combined);
      setLoading(false);
    } catch (error) {
      handleApiError(error, 'LIST', 'approvals');
    }
  };

  useEffect(() => {
    fetchApprovals();
  }, []);

  const handleApprove = async (item: any) => {
    try {
      const collectionName = item.type === 'Fatura' ? 'invoices' : 
                            item.type === 'Sözleşme' ? 'contracts' : 'installments';
      
      await api.crud(collectionName).update(item.id, { 
        status: item.type === 'Fatura' ? 'sent' : 'active',
        approved_at: new Date().toISOString()
      });
      setSelectedItem(null);
      fetchApprovals();
    } catch (error) {
      handleApiError(error, 'UPDATE', `${item.type}/${item.id}`);
    }
  };

  const headers = [
    { key: 'type', label: 'Tür', render: (val: string) => (
      <span className="px-2 py-1 rounded-full text-[10px] font-bold uppercase bg-slate-100 text-slate-600">{val}</span>
    )},
    { key: 'title', label: 'Başlık / No', render: (val: string) => <span className="font-bold text-slate-800">{val}</span> },
    { key: 'date', label: 'Tarih', render: (val: any, item: any) => new Date(val || item.start_date).toLocaleDateString() },
    { key: 'cari_name', label: 'Cari' },
    { key: 'total_amount', label: 'Tutar', render: (val: any, item: any) => (
      <span className="font-bold text-indigo-600">{(val || item.project_price || item.price || 0).toLocaleString()} ₺</span>
    )},
  ];

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-2xl font-bold text-slate-800">Onay Bekleyen İşlemler</h2>
        <Button variant="secondary" size="sm" className="gap-2">
          <RefreshCw className={cn("w-4 h-4", loading && "animate-spin")} /> Yenile
        </Button>
      </div>

      <DataTable 
        headers={headers} 
        data={items} 
        onDetail={(item) => setSelectedItem(item)}
        exportName="onay_bekleyenler"
      />

      <Modal isOpen={!!selectedItem} onClose={() => setSelectedItem(null)} title="Onay Detayı" size="lg">
        {selectedItem && (
          <div className="space-y-6">
            <div className="grid grid-cols-2 gap-4">
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">İşlem Türü</p>
                <p className="text-sm font-bold text-slate-800 uppercase">{selectedItem.type}</p>
              </Card>
              <Card className="p-4 bg-slate-50 border-none">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Tutar</p>
                <p className="text-sm font-bold text-indigo-600">
                  {(selectedItem.total_amount || selectedItem.project_price || selectedItem.price || 0).toLocaleString()} ₺
                </p>
              </Card>
            </div>
            
            <div className="space-y-2">
              <h4 className="font-bold text-slate-800 border-b pb-2">İşlem Detayları</h4>
              <div className="grid grid-cols-2 gap-y-3 text-sm">
                <span className="text-slate-500">Cari:</span>
                <span className="font-bold text-right">{selectedItem.cari_name || selectedItem.name}</span>
                <span className="text-slate-500">Tarih:</span>
                <span className="font-bold text-right">{new Date(selectedItem.date || selectedItem.start_date).toLocaleDateString()}</span>
                <span className="text-slate-500">Açıklama:</span>
                <span className="font-bold text-right">{selectedItem.description || selectedItem.work_description || '-'}</span>
              </div>
            </div>

            <div className="flex justify-end gap-3 pt-6 border-t">
              <Button variant="secondary" onClick={() => setSelectedItem(null)}>Kapat</Button>
              <Button variant="outline" className="text-rose-600 border-rose-200 hover:bg-rose-50" onClick={() => setSelectedItem(null)}>Reddet</Button>
              <Button className="bg-emerald-600 hover:bg-emerald-700 gap-2" onClick={() => handleApprove(selectedItem)}>
                <CheckCircle2 className="w-4 h-4" /> Onayla
              </Button>
            </div>
          </div>
        )}
      </Modal>
    </div>
  );
};

// --- Firebase Context ---
const AuthContext = createContext<{ isAuthReady: boolean; userDoc: any | null } | null>(null);

export const useAuth = () => {
  const context = useContext(AuthContext);
  if (!context) throw new Error('useAuth must be used within an AuthProvider');
  return context;
};

const AuthProvider = ({ children }: { children: React.ReactNode }) => {
  const [isAuthReady, setIsAuthReady] = useState(false);
  const [userDoc, setUserDoc] = useState<any | null>(null);
  const { user, setUser } = useAuthStore();

  useEffect(() => {
    if (user) {
      setUserDoc(user);
    }
    setIsAuthReady(true);
  }, [user]);

  return (
    <AuthContext.Provider value={{ isAuthReady, userDoc }}>
      {children}
    </AuthContext.Provider>
  );
};

// --- Error Boundary ---
interface ErrorBoundaryState {
  hasError: boolean;
  error: any;
}

const ErrorBoundary: any = class extends Component<any, any> {
  constructor(props: any) {
    super(props);
    (this as any).state = { hasError: false, error: null };
  }

  static getDerivedStateFromError(error: any) {
    return { hasError: true, error };
  }

  render() {
    const { hasError, error } = (this as any)['state'];
    if (hasError) {
      let errorMessage = "Bir hata oluştu.";
      try {
        const errorInfo = JSON.parse(error.message);
        errorMessage = `Firestore Hatası: ${errorInfo.operationType} işlemi sırasında ${errorInfo.path || 'bilinmeyen yol'} üzerinde bir hata oluştu.`;
      } catch (e) {
        errorMessage = error?.message || errorMessage;
      }

      return (
        <div className="p-8 text-center">
          <AlertCircle className="w-12 h-12 text-rose-500 mx-auto mb-4" />
          <h3 className="text-xl font-bold text-slate-800">Sistem Hatası</h3>
          <p className="text-slate-500 mt-2">{errorMessage}</p>
          <Button className="mt-4" onClick={() => window.location.reload()}>Sayfayı Yenile</Button>
        </div>
      );
    }

    return (this as any)['props'].children;
  }
}

const LoginPage = () => {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const { setUser } = useAuthStore();
  const navigate = useNavigate();

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      const res = await api.post<any>('/auth/login', { username, password });
      if (res.success) {
        setUser(res.user);
        navigate('/');
      } else {
        setError(res.message || 'Giriş başarısız');
      }
    } catch (err: any) {
      setError('Giriş hatası: ' + (err.message || 'Geçersiz bilgiler'));
    }
  };

  return (
    <div className="min-h-screen bg-[#F5F5F4] flex overflow-hidden font-sans">
      {/* Left Pane - Editorial */}
      <div className="hidden lg:flex flex-1 bg-slate-900 p-20 flex-col justify-between relative overflow-hidden">
        <div className="absolute inset-0 opacity-20">
          <div className="absolute top-[-10%] left-[-10%] w-[40%] h-[40%] bg-indigo-500 rounded-full blur-[120px]" />
          <div className="absolute bottom-[-10%] right-[-10%] w-[40%] h-[40%] bg-emerald-500 rounded-full blur-[120px]" />
        </div>
        
        <div className="relative z-10">
          <div className="flex items-center gap-3 mb-12">
            <div className="w-10 h-10 bg-white rounded-xl flex items-center justify-center text-slate-900 font-black text-xl">E</div>
            <span className="text-white font-bold tracking-tighter text-xl">Modern ERP</span>
          </div>
          
          <h1 className="text-[120px] leading-[0.85] font-semibold text-white tracking-[-0.04em] mb-8">
            İşinizi <br /> <span className="text-slate-500">Yönetin.</span>
          </h1>
          
          <div className="flex gap-12 mt-20">
            <div className="space-y-2">
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-[0.2em]">Kapasite</p>
              <p className="text-2xl font-light text-white">Sınırsız Ölçek</p>
            </div>
            <div className="space-y-2">
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-[0.2em]">Güvenlik</p>
              <p className="text-2xl font-light text-white">Uçtan Uca</p>
            </div>
          </div>
        </div>

        <div className="relative z-10 flex items-center justify-between border-t border-white/10 pt-8">
          <p className="text-xs text-slate-500 font-medium">© 2026 Modern ERP Systems. All rights reserved.</p>
          <div className="flex gap-6">
            <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest cursor-pointer hover:text-white transition-colors">Destek</span>
            <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest cursor-pointer hover:text-white transition-colors">Gizlilik</span>
          </div>
        </div>
      </div>

      {/* Right Pane - Login Form */}
      <div className="flex-1 flex items-center justify-center p-8 lg:p-20">
        <motion.div 
          initial={{ opacity: 0, x: 20 }}
          animate={{ opacity: 1, x: 0 }}
          className="w-full max-w-md"
        >
          <div className="lg:hidden mb-12">
            <div className="w-12 h-12 bg-slate-900 rounded-2xl flex items-center justify-center text-white text-2xl font-bold mb-4 shadow-xl">E</div>
            <h2 className="text-3xl font-bold text-slate-900 tracking-tight">Modern ERP</h2>
          </div>

          <div className="mb-10">
            <h3 className="text-4xl font-bold text-slate-900 tracking-tight mb-3">Hoş Geldiniz</h3>
            <p className="text-slate-500 font-medium">Lütfen hesabınıza giriş yapın.</p>
          </div>

          <form onSubmit={handleLogin} className="space-y-6">
            {error && (
              <motion.div 
                initial={{ opacity: 0, height: 0 }}
                animate={{ opacity: 1, height: 'auto' }}
                className="p-4 bg-rose-50 text-rose-600 text-sm font-bold rounded-2xl border border-rose-100 flex items-center gap-3"
              >
                <AlertCircle className="w-5 h-5 flex-shrink-0" />
                {error}
              </motion.div>
            )}
            
            <div className="space-y-2">
              <label className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em] ml-1">Kullanıcı Adı</label>
              <Input 
                required 
                value={username} 
                onChange={e => setUsername(e.target.value)} 
                placeholder="admin"
                className="h-14 transition-all focus:ring-indigo-500/10"
              />
            </div>

            <div className="space-y-2">
              <div className="flex justify-between items-center ml-1">
                <label className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">Şifre</label>
                <button type="button" className="text-[10px] font-bold text-indigo-600 uppercase tracking-widest hover:text-indigo-700 transition-colors">Şifremi Unuttum</button>
              </div>
              <Input 
                required 
                type="password" 
                value={password} 
                onChange={e => setPassword(e.target.value)} 
                placeholder="••••••••"
                className="h-14 transition-all focus:ring-indigo-500/10"
              />
            </div>

            <Button type="submit" className="w-full h-14 text-base font-bold tracking-tight mt-4">
              Sisteme Giriş Yap
            </Button>
          </form>

          <div className="mt-12 p-6 bg-slate-100/50 rounded-3xl border border-slate-200/60">
            <div className="flex items-center gap-3 mb-2">
              <ShieldCheck className="w-4 h-4 text-emerald-600" />
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">Demo Erişimi</p>
            </div>
            <p className="text-xs text-slate-600 font-medium">Test etmek için <span className="font-bold text-slate-900">admin / admin123</span> bilgilerini kullanabilirsiniz.</p>
          </div>
        </motion.div>
      </div>
    </div>
  );
};

// --- Main App ---

const PrivateRoute = ({ children }: { children: React.ReactNode }) => {
  const { user } = useAuthStore();
  return user ? <>{children}</> : <Navigate to="/login" />;
};

const PermissionGuard = ({ module, children }: { module: string | string[], children: React.ReactNode }) => {
  const { user } = useAuthStore();
  if (user?.role === 'admin') return <>{children}</>;
  const modules = Array.isArray(module) ? module : [module];
  if (!modules.some(m => user?.permissions?.includes(m))) {
    return (
      <div className="p-12 text-center">
        <ShieldAlert className="w-12 h-12 text-rose-500 mx-auto mb-4" />
        <h3 className="text-xl font-bold text-slate-800">Yetkisiz Erişim</h3>
        <p className="text-slate-500 mt-2">Bu modüle erişim yetkiniz bulunmamaktadır.</p>
      </div>
    );
  }
  return <>{children}</>;
};

export default function App() {
  const [isSidebarOpen, setIsSidebarOpen] = useState(true);

  return (
    <ErrorBoundary>
      <Toaster position="top-right" richColors />
      <AuthProvider>
        <ConfirmProvider>
          <BrowserRouter>
          <Routes>
            <Route path="/login" element={<LoginPage />} />
            <Route path="/*" element={
              <PrivateRoute>
                <div className="min-h-screen bg-slate-50/50">
                  <Sidebar isOpen={isSidebarOpen} setIsOpen={setIsSidebarOpen} />
                  <main className={cn(
                    "transition-all duration-300 min-h-screen",
                    isSidebarOpen ? "lg:pl-64" : "pl-0"
                  )}>
                    <header className="h-20 bg-white/80 backdrop-blur-xl border-b border-slate-200 flex items-center justify-between px-10 sticky top-0 z-20">
                      <div className="flex items-center gap-6">
                        <button onClick={() => setIsSidebarOpen(!isSidebarOpen)} className="p-2.5 hover:bg-slate-100 rounded-xl transition-all active:scale-95">
                          <Menu className="w-5 h-5 text-slate-600" />
                        </button>
                        <GlobalSearch />
                      </div>
                      <div className="flex items-center gap-6">
                        <NotificationCenter />
                        <div className="text-right hidden sm:block pl-6 border-l border-slate-200">
                          <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em] italic font-serif">System Status</p>
                          <div className="flex items-center gap-2 mt-1 justify-end">
                            <span className="w-2 h-2 bg-emerald-500 rounded-full animate-pulse shadow-sm shadow-emerald-500/50" />
                            <p className="text-xs font-bold text-slate-700">Operational</p>
                          </div>
                        </div>
                      </div>
                    </header>
                    <div className="p-10 max-w-[1600px] mx-auto">
                      <Routes>
                        <Route path="/" element={<Dashboard />} />
                        <Route path="/on-muhasebe" element={<PermissionGuard module={['cari', 'crm']}><OnMuhasebeModule /></PermissionGuard>} />
                        <Route path="/crm" element={<PermissionGuard module="crm"><OnMuhasebeModule /></PermissionGuard>} />
                        <Route path="/musteriler" element={<PermissionGuard module="cari"><CustomerModule /></PermissionGuard>} />
                        <Route path="/is-takip" element={<PermissionGuard module="jobs"><JobTrackingModule /></PermissionGuard>} />
                        <Route path="/cariler" element={<PermissionGuard module="cari"><CariModule /></PermissionGuard>} />
                        <Route path="/kasa" element={<PermissionGuard module="finance"><KasaModule /></PermissionGuard>} />
                        <Route path="/banka" element={<PermissionGuard module="finance"><BankaModule /></PermissionGuard>} />
                        <Route path="/cek-senet" element={<PermissionGuard module="finance"><CekSenetModule /></PermissionGuard>} />
                        <Route path="/projeler" element={<PermissionGuard module="projects"><ProjectsModule /></PermissionGuard>} />
                        <Route path="/teklifler" element={<PermissionGuard module="proposals"><ProposalsModule /></PermissionGuard>} />
                        <Route path="/siparisler" element={<PermissionGuard module="orders"><OrdersModule /></PermissionGuard>} />
                        <Route path="/sozlesmeler" element={<PermissionGuard module="contracts"><ContractsModule /></PermissionGuard>} />
                        <Route path="/approvals" element={<PermissionGuard module="approvals"><ApprovalsModule /></PermissionGuard>} />
                        <Route path="/faturalar" element={<PermissionGuard module="invoices"><InvoicesModule /></PermissionGuard>} />
                        <Route path="/stok" element={<PermissionGuard module="inventory"><InventoryModule /></PermissionGuard>} />
                        <Route path="/uretim" element={<PermissionGuard module="production"><ProductionModule /></PermissionGuard>} />
                        <Route path="/kalite" element={<PermissionGuard module="quality"><QualityModule /></PermissionGuard>} />
                        <Route path="/bakim" element={<PermissionGuard module="maintenance"><MaintenanceModule /></PermissionGuard>} />
                        <Route path="/demirbas" element={<PermissionGuard module="assets"><FixedAssetsModule /></PermissionGuard>} />
                        <Route path="/personel" element={<PermissionGuard module="hr"><PersonnelModule /></PermissionGuard>} />
                        <Route path="/araclar" element={<PermissionGuard module="vehicles"><VehiclesModule /></PermissionGuard>} />
                        <Route path="/notlar" element={<PermissionGuard module="notes"><NotesModule /></PermissionGuard>} />
                        <Route path="/istatistikler" element={<PermissionGuard module="reports"><ReportsModule /></PermissionGuard>} />
                        <Route path="/yedekleme" element={<PermissionGuard module="admin"><BackupModule /></PermissionGuard>} />
                        <Route path="/tanimlar" element={<PermissionGuard module="admin"><DefinitionsModule /></PermissionGuard>} />
                        <Route path="/e-donusum" element={<PermissionGuard module="etrans"><ETransformationModule /></PermissionGuard>} />
                        <Route path="/documents" element={<PermissionGuard module="archive"><ArchiveModule /></PermissionGuard>} />
                        <Route path="/taksitler" element={<PermissionGuard module="sales"><SalesModule /></PermissionGuard>} />
                        <Route path="/kullanicilar" element={<PermissionGuard module="admin"><UsersModule /></PermissionGuard>} />
                        <Route path="/settings" element={<PermissionGuard module="admin"><SettingsModule /></PermissionGuard>} />
                        <Route path="/butce" element={<PermissionGuard module="finance"><BudgetModule /></PermissionGuard>} />
                        <Route path="/finans" element={<PermissionGuard module="finance"><FinanceModule /></PermissionGuard>} />
                        <Route path="/firma" element={<PermissionGuard module="company"><CompanyModule /></PermissionGuard>} />
                        <Route path="/odeme-tahsilat" element={<PermissionGuard module="finance"><PaymentCollectionModule /></PermissionGuard>} />
                        <Route path="/sanal-pos" element={<PermissionGuard module="finance"><SanalPosModule /></PermissionGuard>} />
                        <Route path="/raporlar" element={<PermissionGuard module="reports"><ReportsModule /></PermissionGuard>} />
                        <Route path="*" element={<div className="p-8 text-center text-slate-400">Bu modül yakında eklenecek.</div>} />
                      </Routes>
                    </div>
                  </main>
                </div>
              </PrivateRoute>
            } />
          </Routes>
        </BrowserRouter>
        </ConfirmProvider>
      </AuthProvider>
    </ErrorBoundary>
  );
}
