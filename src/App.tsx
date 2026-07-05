import React, { useState, useCallback, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import { 
  Upload, 
  Brain, 
  BarChart3, 
  FileText, 
  Plus, 
  Settings as SettingsIcon, 
  Save, 
  Edit3, 
  Trash2, 
  ChevronDown, 
  ChevronUp, 
  CheckCircle2, 
  AlertCircle,
  PieChart,
  LogOut,
  Key,
  BookOpen,
  X,
  Calendar,
  Layers,
  Clock,
  FileSpreadsheet,
  Printer,
  FileDown,
  Download,
  Star,
  Check,
  Heart,
  XCircle,
  Sparkles,
  AlertTriangle,
  User,
  Database,
  Archive,
  Search
} from 'lucide-react';
import { Document, Packer, Paragraph, TextRun, AlignmentType, Table, TableRow, TableCell, WidthType, VerticalAlign, HeightRule, BorderStyle } from 'docx';
import { saveAs } from 'file-saver';
import { GoogleGenAI } from "@google/genai";
import { generateExamPrompt, examSchema } from './services/geminiService';
import { cn } from './lib/utils';
import { Settings } from './components/Settings';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import { auth, db, googleProvider, logUserActivity, submitFeedback } from './firebase';
import { signInWithPopup, onAuthStateChanged, User as FirebaseUser, signOut } from 'firebase/auth';
import { collection, query, orderBy, onSnapshot, limit, doc, getDoc, setDoc, addDoc, deleteDoc, getDocs, serverTimestamp, where } from 'firebase/firestore';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell,
  PieChart as RePieChart,
  Pie
} from 'recharts';

// --- Types ---
type Grade = '1' | '2' | '3' | '4' | '5';
type Period = 'Cuối kì I' | 'Cuối năm';
type Structure = '1' | '2' | '3';

interface MatrixConfig {
  tnRatio: number;
  vdRatio: number;
  mcCount: number;
  tfCount: number;
  matchCount: number;
  fillCount: number;
  essayNB: number;
  essayTH: number;
  essayVD: number;
  practiceCount: number;
  essayNBPoints: number;
  essayTHPoints: number;
  essayVDPoints: number;
  practicePoints: number;
  mcPoints: number;
  tfPoints: number;
  matchPoints: number;
  fillPoints: number;
}

interface ExamQuestion {
  id: number;
  points: number;
  type: 'mc' | 'tf' | 'match' | 'fill' | 'essay' | 'practice';
  content: string;
  subQuestions?: {
    label: string;
    content: string;
    options?: string[];
    answer?: string;
  }[];
  options?: string[];
  answer?: string;
}

interface ExamSection {
  title: string;
  questions: ExamQuestion[];
}

interface MatrixRow {
  stt: number;
  topic: string;
  content: string;
  learningOutcome: string;
  lessons: number;
  ratio: number;
  mc: { nb: number; th: number; vd: number };
  tf: { nb: number; th: number; vd: number };
  match: { nb: number; th: number; vd: number };
  fill: { nb: number; th: number; vd: number };
  essay: { nb: number; th: number; vd: number };
  totalQuestions: number;
  totalPoints: number;
  percentage: number;
}

interface ExamData {
  header: {
    ubnd: string;
    school: string;
    title: string;
    subject: string;
    year: string;
    time: string;
  };
  sections: ExamSection[];
  matrix: MatrixRow[];
}

// --- Components ---

const Footer = () => (
  <footer className="bg-blue-600 text-white py-12 px-6 mt-20 no-print">
    <div className="max-w-7xl mx-auto flex flex-col items-center text-center space-y-6">
      <div className="flex flex-col items-center gap-4">
        <div className="bg-white p-3 rounded-2xl shadow-lg">
          <Brain className="w-10 h-10 text-blue-600" />
        </div>
        <div className="space-y-1">
          <h3 className="text-xl md:text-2xl font-bold tracking-tight uppercase whitespace-nowrap font-serif">TRỢ LÝ TẠO ĐỀ - MA TRẬN</h3>
          <p className="text-sm font-medium opacity-80 italic tracking-wide">AI-Powered Primary IT Exam & Matrix Generator</p>
        </div>
      </div>
      
      <div className="space-y-2 pt-4 border-t border-white/10 w-full max-w-2xl">
        <p className="text-base font-medium">© 2026 Phát triển bởi <span className="font-black text-white">Vi Quỳnh Như</span></p>
        <p className="text-sm opacity-90">Trường PTDTBT Tiểu học Chí Cà – Xín Mần – Tuyên Quang</p>
        <p className="text-sm font-bold mt-1">SĐT: 0366 773 888</p>
        <div className="flex items-center justify-center gap-6 mt-4 pt-4 border-t border-white/10">
          <div className="flex items-center gap-2 text-[10px] font-bold uppercase tracking-widest opacity-60">
            <Check className="w-3 h-3" /> Bảo mật AI
          </div>
          <div className="flex items-center gap-2 text-[10px] font-bold uppercase tracking-widest opacity-60">
            <Check className="w-3 h-3" /> Dữ liệu mã hóa
          </div>
          <div className="flex items-center gap-2 text-[10px] font-bold uppercase tracking-widest opacity-60">
            <Check className="w-3 h-3" /> Hỗ trợ 24/7
          </div>
        </div>
      </div>

      <div className="bg-white/10 backdrop-blur-md px-8 py-3 rounded-full border border-white/20 flex items-center gap-3 text-sm font-bold shadow-xl">
        <CheckCircle2 className="w-5 h-5 text-emerald-400" />
        <span className="tracking-wide">"AI trong tay - tạo đề dễ ngay"</span>
      </div>
    </div>
  </footer>
);

export default function App() {
  const quickCreateRef = useRef<HTMLDivElement>(null);
  const [apiKey, setApiKey] = useState<string>(localStorage.getItem('gemini_api_key') || '');
  const [isLoggedIn, setIsLoggedIn] = useState(!!localStorage.getItem('gemini_api_key'));
  const [activeTab, setActiveTab] = useState<'dashboard' | 'generate' | 'analyze' | 'preview' | 'settings' | 'admin' | 'warehouse'>('dashboard');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [user, setUser] = useState<any>(null);
  const [isAdmin, setIsAdmin] = useState(false);
  const [userStatus, setUserStatus] = useState<'approved' | 'pending' | 'blocked' | 'loading'>('loading');
  const [allUsers, setAllUsers] = useState<any[]>([]);
  const pendingUsersCount = allUsers.filter(u => u.status === 'pending').length;
  const [usageStats, setUsageStats] = useState<any[]>([]);
  const [profileInfo, setProfileInfo] = useState({
    fullName: '',
    phoneNumber: '',
    schoolName: ''
  });
  const [showAllExamsAdmin, setShowAllExamsAdmin] = useState(false);

  // Document Categories State
  const [sourceFiles, setSourceFiles] = useState<File[]>([]);
  const [sgkFiles, setSgkFiles] = useState<File[]>([]);
  const [showFeedbackModal, setShowFeedbackModal] = useState(false);
  const [feedbackRating, setFeedbackRating] = useState(0);
  const [feedbackComment, setFeedbackComment] = useState('');
  const [feedbacks, setFeedbacks] = useState<any[]>([]);
  const [showNewUserToast, setShowNewUserToast] = useState(false);
  const [lastUserCount, setLastUserCount] = useState(0);

  const handleFileSelection = async (e: React.ChangeEvent<HTMLInputElement>, type: 'source' | 'sgk') => {
    if (e.target.files) {
      const newFiles = Array.from(e.target.files);
      if (type === 'source') {
        setSourceFiles(prev => [...prev, ...newFiles]);
      } else {
        setSgkFiles(prev => [...prev, ...newFiles]);
      }
    }
  };

  const [sgkCatalog, setSgkCatalog] = useState<string>(localStorage.getItem('sgk_catalog') || '');

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      if (u) {
        setUser(u);
        const email = u.email?.toLowerCase().trim();
        const isUserAdmin = email === 'viquynhnhu1990@gmail.com';
        setIsAdmin(isUserAdmin);
        if (isUserAdmin) setIsLoggedIn(true);
      } else {
        // If not logged in with Firebase, check if there is a guest profile
        const savedProfile = localStorage.getItem('guest_profile_info');
        const savedKey = localStorage.getItem('gemini_api_key');
        if (savedProfile && savedKey) {
          try {
            const profile = JSON.parse(savedProfile);
            const guestUser = {
              uid: 'guest_local',
              email: (profile.phoneNumber || 'guest') + '@guest.local',
              displayName: profile.fullName || 'Giáo viên Khách',
              photoURL: 'https://images.unsplash.com/photo-1535713875002-d1d0cf377fde?auto=format&fit=crop&w=150&q=80',
              isGuest: true
            };
            setUser(guestUser);
            setProfileInfo(profile);
            setIsAdmin(false);
            setUserStatus('approved');
            setIsLoggedIn(true);
          } catch (e) {
            setIsAdmin(false);
            setUserStatus('approved');
          }
        } else {
          setIsAdmin(false);
          setUserStatus('approved');
        }
      }
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!user) {
      setUserStatus('approved');
      return;
    }

    if (user.isGuest) {
      setUserStatus('approved');
      setIsLoggedIn(true);
      return;
    }

    // Admin email bypass
    const email = user.email?.toLowerCase().trim();
    if (email === 'viquynhnhu1990@gmail.com') {
      setUserStatus('approved');
      setIsAdmin(true);
      setIsLoggedIn(true);
      return;
    }

    setUserStatus('loading');
    const userRef = doc(db, 'users', user.uid);
    const unsubscribeStatus = onSnapshot(userRef, (docSnap) => {
      if (docSnap.exists()) {
        const data = docSnap.data();
        setUserStatus(data.status || 'pending');
        setProfileInfo({
          fullName: data.fullName || user.displayName || '',
          phoneNumber: data.phoneNumber || '',
          schoolName: data.schoolName || ''
        });
        // If they have a profile, they can enter the app (to see main content or pending screen)
        setIsLoggedIn(true);
      } else {
        setUserStatus('pending');
        setProfileInfo(prev => ({ ...prev, fullName: user.displayName || '' }));
        // New user with no profile document yet - stay on login screen to fill the form
      }
    }, (err) => {
      console.error("Error listening to status:", err);
      // Only fallback to approved if we are sure it's a transient error
      // For now, let's not auto-approve on error to be safe
    });

    return () => unsubscribeStatus();
  }, [user]);

  useEffect(() => {
    if (isAdmin && activeTab === 'admin') {
      const qUsers = query(collection(db, 'users'), orderBy('lastLogin', 'desc'));
      const unsubscribeUsers = onSnapshot(qUsers, (snapshot) => {
        const users = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
        
        // Show notification if new user added
        if (lastUserCount > 0 && users.length > lastUserCount) {
          const newUser = users[0] as any;
          if (newUser.status === 'pending') {
            setShowNewUserToast(true);
            setTimeout(() => setShowNewUserToast(false), 5000);
          }
        }
        
        setAllUsers(users);
        setLastUserCount(users.length);
      });

      const q = query(collection(db, 'usage_logs'), orderBy('timestamp', 'desc'), limit(50));
      const unsubscribe = onSnapshot(q, (snapshot) => {
        const logs = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
        setUsageStats(logs);
      });
      
      const qFeedback = query(collection(db, 'feedbacks'), orderBy('timestamp', 'desc'), limit(50));
      const unsubscribeFeedback = onSnapshot(qFeedback, (snapshot) => {
        const fb = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
        setFeedbacks(fb);
      });

      return () => {
        unsubscribeUsers();
        unsubscribe();
        unsubscribeFeedback();
      };
    }
  }, [isAdmin, activeTab]);

  // Listen to saved exams from Firestore or LocalStorage
  useEffect(() => {
    if (user && isLoggedIn && userStatus === 'approved') {
      if (user.isGuest) {
        const localExams = JSON.parse(localStorage.getItem('guest_saved_exams') || '[]');
        setSavedExams(localExams);
        return;
      }

      const qExams = (isAdmin && showAllExamsAdmin) 
        ? query(collection(db, 'saved_exams'))
        : query(collection(db, 'saved_exams'), where('userId', '==', user.uid));

      const unsubscribeExams = onSnapshot(qExams, (snapshot) => {
        const exams = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
        
        // Sort client-side by 'createdAt' descending to avoid composite index requirement
        exams.sort((a: any, b: any) => {
          const aTime = a.createdAt?.toDate ? a.createdAt.toDate().getTime() : (a.createdAt ? new Date(a.createdAt).getTime() : 0);
          const bTime = b.createdAt?.toDate ? b.createdAt.toDate().getTime() : (b.createdAt ? new Date(b.createdAt).getTime() : 0);
          return bTime - aTime;
        });

        setSavedExams(exams);
      }, (error) => {
        console.error("Error listening to saved exams:", error);
      });
      return () => unsubscribeExams();
    }
  }, [user, isLoggedIn, userStatus, isAdmin, showAllExamsAdmin]);

  const handleSaveExam = async (customTitle?: string) => {
    if (!user || !examData) return;
    setSaveExamLoading(true);
    try {
      const titleToSave = customTitle?.trim() || examData.header.title || `Đề thi ${examData.header.subject || 'chưa đặt tên'} - Lớp ${grade}`;
      const examPayload = {
        userId: user.uid,
        createdAt: new Date().toISOString(),
        title: titleToSave,
        subject: examData.header.subject || subject || '',
        grade: grade || '',
        year: examData.header.year || '',
        time: examData.header.time || '',
        school: examData.header.school || '',
        examData: examData
      };

      if (user.isGuest) {
        // Save locally
        const localExams = JSON.parse(localStorage.getItem('guest_saved_exams') || '[]');
        const newExam = {
          id: 'guest_' + Date.now(),
          ...examPayload
        };
        const updated = [newExam, ...localExams];
        localStorage.setItem('guest_saved_exams', JSON.stringify(updated));
        setSavedExams(updated);
        setShowSaveNamingModal(false);
        setCustomSaveTitle('');
        if (confirm(`Lưu đề "${titleToSave}" vào Kho thành công!\n\nBạn có muốn chuyển sang mục 'Kho đề' để xem và quản lý ngay không?`)) {
          setActiveTab('warehouse');
        }
        return;
      }

      await addDoc(collection(db, 'saved_exams'), {
        ...examPayload,
        createdAt: serverTimestamp()
      });
      await logUserActivity('Lưu đề thi', `Đã lưu đề "${titleToSave}" vào Kho đề`);
      setShowSaveNamingModal(false);
      setCustomSaveTitle('');
      if (confirm(`Lưu đề "${titleToSave}" vào Kho thành công!\n\nBạn có muốn chuyển sang mục 'Kho đề' để xem và quản lý ngay không?`)) {
        setActiveTab('warehouse');
      }
    } catch (err: any) {
      console.error("Error saving exam:", err);
      alert("Đã xảy ra lỗi khi lưu đề: " + err.message);
    } finally {
      setSaveExamLoading(false);
    }
  };

  const handleDeleteExam = async (examId: string, examTitle: string) => {
    if (!confirm(`Bạn có chắc chắn muốn xóa đề "${examTitle}" khỏi Kho đề không?`)) {
      return;
    }
    try {
      if (user?.isGuest) {
        const localExams = JSON.parse(localStorage.getItem('guest_saved_exams') || '[]');
        const updated = localExams.filter((e: any) => e.id !== examId);
        localStorage.setItem('guest_saved_exams', JSON.stringify(updated));
        setSavedExams(updated);
        alert("Đã xóa đề thi thành công!");
        return;
      }

      await deleteDoc(doc(db, 'saved_exams', examId));
      alert("Đã xóa đề thi thành công!");
      await logUserActivity('Xóa đề thi', `Đã xóa đề "${examTitle}" từ Kho đề`);
    } catch (err: any) {
      console.error("Error deleting exam:", err);
      alert("Đã xảy ra lỗi khi xóa đề: " + err.message);
    }
  };

  const handleLoadExam = (exam: any) => {
    setExamData(exam.examData);
    if (exam.grade) setGrade(exam.grade);
    if (exam.subject) setSubject(exam.subject);
    setActiveTab('preview');
  };

  const handleDownloadSavedExamDirectly = (exam: any, type: 'exam' | 'answer' | 'matrix') => {
    setExamData(exam.examData);
    if (exam.grade) setGrade(exam.grade);
    if (exam.subject) setSubject(exam.subject);
    
    setTimeout(() => {
      if (type === 'exam') {
        downloadWord();
      } else if (type === 'answer') {
        downloadAnswerKeyWord();
      } else if (type === 'matrix') {
        downloadMatrixWord();
      }
    }, 200);
  };

  // Config State
  const [grade, setGrade] = useState<Grade>('3');
  const [subject, setSubject] = useState<string>('Tin học');

  const allSubjects = [
    'Toán',
    'Tiếng Anh',
    'Tin học',
    'Công nghệ',
    'Khoa học',
    'Lịch sử & Địa lý'
  ];

  const subjects = (grade === '1' || grade === '2')
    ? ['Toán', 'Tiếng Anh']
    : grade === '3'
    ? ['Toán', 'Tiếng Anh', 'Tin học', 'Công nghệ']
    : ['Toán', 'Tiếng Anh', 'Tin học', 'Công nghệ', 'Khoa học', 'Lịch sử & Địa lý'];
  const [period, setPeriod] = useState<Period>('Cuối kì I');
  const [examTitle, setExamTitle] = useState('ĐỀ KIỂM TRA ĐỊNH KỲ CUỐI KÌ I');
  const [schoolYear, setSchoolYear] = useState('2025 - 2026');
  const [duration, setDuration] = useState('35 phút');
  const [bookSet, setBookSet] = useState('Kết nối tri thức');
  const [structure, setStructure] = useState<Structure>('1');
  const [showMatrix, setShowMatrix] = useState(false);
  const [matrix, setMatrix] = useState<MatrixConfig>({
    tnRatio: 60,
    vdRatio: 40,
    mcCount: 4,
    tfCount: 1,
    matchCount: 2,
    fillCount: 1,
    essayNB: 1,
    essayTH: 1,
    essayVD: 1,
    practiceCount: 1,
    essayNBPoints: 1,
    essayTHPoints: 1,
    essayVDPoints: 1,
    practicePoints: 1,
    mcPoints: 0.5,
    tfPoints: 1,
    matchPoints: 1,
    fillPoints: 1
  });

  const [files, setFiles] = useState<File[]>([]);
  const [examData, setExamData] = useState<ExamData | null>(null);
  const [matrixRows, setMatrixRows] = useState<any[]>([]);
  const [isEditing, setIsEditing] = useState(false);
  const [showAnswerKey, setShowAnswerKey] = useState(false);
  const [showMatrixView, setShowMatrixView] = useState(false);

  // Saved Exams System State
  const [savedExams, setSavedExams] = useState<any[]>([]);
  const [saveExamLoading, setSaveExamLoading] = useState(false);
  const [showSaveNamingModal, setShowSaveNamingModal] = useState(false);
  const [customSaveTitle, setCustomSaveTitle] = useState('');
  const [warehouseSearch, setWarehouseSearch] = useState('');
  const [warehouseGradeFilter, setWarehouseGradeFilter] = useState('all');
  const [warehouseSubjectFilter, setWarehouseSubjectFilter] = useState('all');

  const [matrixAnalysis, setMatrixAnalysis] = useState<{
    isValid: boolean;
    totalQuestions: number;
    totalPoints: number;
    checks: { title: string; status: 'success' | 'warning' | 'error'; message: string }[];
    warnings: string[];
    suggestions: string[];
    suggestedMatrix?: {
      mcCount: number;
      tfCount: number;
      matchCount: number;
      fillCount: number;
      essayNB: number;
      essayNBPoints: number;
      essayTH: number;
      essayTHPoints: number;
      essayVD: number;
      essayVDPoints: number;
      practiceCount: number;
      practicePoints: number;
    };
  } | null>(null);
  const [analyzingMatrix, setAnalyzingMatrix] = useState(false);

  const [suggestedMatrixEdit, setSuggestedMatrixEdit] = useState<{
    mcCount: number;
    tfCount: number;
    matchCount: number;
    fillCount: number;
    essayNB: number;
    essayNBPoints: number;
    essayTH: number;
    essayTHPoints: number;
    essayVD: number;
    essayVDPoints: number;
    practiceCount: number;
    practicePoints: number;
  } | null>(null);

  useEffect(() => {
    if (matrixAnalysis?.suggestedMatrix) {
      setSuggestedMatrixEdit({
        ...matrixAnalysis.suggestedMatrix
      });
    } else {
      setSuggestedMatrixEdit(null);
    }
  }, [matrixAnalysis]);

  useEffect(() => {
    if (structure === '1') {
      if (grade === '3') {
        setMatrix({
          tnRatio: 60,
          vdRatio: 40,
          mcCount: 4,
          tfCount: 1,
          matchCount: 2,
          fillCount: 1,
          essayNB: 1,
          essayTH: 1,
          essayVD: 1,
          practiceCount: 1,
          essayNBPoints: 1,
          essayTHPoints: 1,
          essayVDPoints: 1,
          practicePoints: 1,
          mcPoints: 0.5,
          tfPoints: 1,
          matchPoints: 1,
          fillPoints: 1
        });
      } else if (grade === '4') {
        setMatrix({
          tnRatio: 60,
          vdRatio: 40,
          mcCount: 6,
          tfCount: 1,
          matchCount: 1,
          fillCount: 1,
          essayNB: 1,
          essayTH: 1,
          essayVD: 0,
          practiceCount: 1,
          essayNBPoints: 1,
          essayTHPoints: 1,
          essayVDPoints: 0,
          practicePoints: 2,
          mcPoints: 0.5,
          tfPoints: 1,
          matchPoints: 1,
          fillPoints: 1
        });
      } else if (grade === '5') {
        setMatrix({
          tnRatio: 50,
          vdRatio: 50,
          mcCount: 4,
          tfCount: 1,
          matchCount: 1,
          fillCount: 1,
          essayNB: 1,
          essayTH: 1,
          essayVD: 1,
          practiceCount: 1,
          essayNBPoints: 1,
          essayTHPoints: 1,
          essayVDPoints: 1,
          practicePoints: 2,
          mcPoints: 0.5,
          tfPoints: 1,
          matchPoints: 1,
          fillPoints: 1
        });
      }
    }
  }, [grade, structure]);

  const updateExamData = (sectionIdx: number, qIdx: number, field: string, value: any, subIdx?: number, optIdx?: number) => {
    if (!examData) return;
    const newData = JSON.parse(JSON.stringify(examData));
    const question = newData.sections[sectionIdx].questions[qIdx];

    if (subIdx !== undefined && question.subQuestions) {
      if (field === 'subContent') {
        question.subQuestions[subIdx].content = value;
      } else if (field === 'subOption' && optIdx !== undefined && question.subQuestions[subIdx].options) {
        question.subQuestions[subIdx].options[optIdx] = value;
      }
    } else if (optIdx !== undefined && question.options) {
      question.options[optIdx] = value;
    } else {
      question[field] = value;
    }
    setExamData(newData);
  };

  const downloadAnswerKey = () => {
    if (!examData) return;
    let content = `HƯỚNG DẪN CHẤM VÀ ĐÁP ÁN\n`;
    content += `MÔN: ${examData.header.subject.replace(/^MÔN:\s*/i, '').replace(/\s*-\s*LỚP\s*\d+$/i, '')} - LỚP ${grade}\n`;
    content += `${examData.header.title}\n`;
    content += `NĂM HỌC: ${examData.header.year.replace(/^NĂM HỌC:\s*/i, '')}\n\n`;
    content += `Câu\tĐáp án / Hướng dẫn chấm\tĐiểm\n`;
    content += `--------------------------------------------------\n`;

    examData.sections.forEach(section => {
      section.questions.forEach(q => {
        let answerText = "";
        if (q.type === 'mc' && q.subQuestions) {
          answerText = q.subQuestions.map((sub: any) => `${sub.label}. ${sub.answer || "(Trống)"}`).join('; ');
        } else if (q.type === 'tf' && q.subQuestions) {
          answerText = q.subQuestions.map((sub: any) => `${sub.label}. ${sub.answer || "(Trống)"}`).join('; ');
        } else if (q.type === 'tf') {
          answerText = q.answer || "(Trống)";
        } else if (q.type === 'match') {
          answerText = q.answer || "(Trống)";
        } else if (q.type === 'fill') {
          answerText = q.answer || "(Trống)";
        } else if (q.type === 'essay' || q.type === 'practice') {
          answerText = q.answer || "Hướng dẫn chấm chi tiết...";
        } else {
          answerText = q.answer || "(Trống)";
        }
        content += `${q.id}\t${answerText}\t${q.points}\n`;
      });
    });

    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `Dap_an_${subject.replace(/\s+/g, '_')}_Lop_${grade}_${period.replace(/\s+/g, '_')}.txt`;
    link.click();
    URL.revokeObjectURL(url);
  };

  const downloadAnswerKeyWord = async () => {
    if (!examData) return;

    try {
      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            // Top Header Table (No Borders)
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: {
                top: { style: BorderStyle.NONE },
                bottom: { style: BorderStyle.NONE },
                left: { style: BorderStyle.NONE },
                right: { style: BorderStyle.NONE },
                insideHorizontal: { style: BorderStyle.NONE },
                insideVertical: { style: BorderStyle.NONE },
              },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({
                      width: { size: 50, type: WidthType.PERCENTAGE },
                      children: [
                        new Paragraph({
                          children: [new TextRun({ text: "UBND XÃ ....................", size: 20 })],
                          alignment: AlignmentType.CENTER,
                        }),
                        new Paragraph({
                          children: [new TextRun({ text: "TRƯỜNG: ...........................................", bold: true, size: 20 })],
                          alignment: AlignmentType.CENTER,
                        }),
                      ],
                    }),
                    new TableCell({
                      width: { size: 50, type: WidthType.PERCENTAGE },
                      children: [
                        new Paragraph({
                          children: [new TextRun({ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold: true, size: 20 })],
                          alignment: AlignmentType.CENTER,
                        }),
                        new Paragraph({
                          children: [new TextRun({ text: "Độc lập - Tự do - Hạnh phúc", bold: true, size: 20 })],
                          alignment: AlignmentType.CENTER,
                        }),
                        new Paragraph({
                          children: [new TextRun({ text: "--------------------------", size: 18 })],
                          alignment: AlignmentType.CENTER,
                        }),
                      ],
                    }),
                  ],
                }),
              ],
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            
            // Title
            new Paragraph({
              children: [
                new TextRun({ text: "HƯỚNG DẪN CHẤM VÀ ĐÁP ÁN ĐỀ THI", bold: true, size: 28 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `MÔN: ${examData.header.subject.replace(/^MÔN:\s*/i, '').replace(/\s*-\s*LỚP\s*\d+$/i, '').toUpperCase()} - LỚP ${grade}`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: examData.header.title.toUpperCase(), bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `NĂM HỌC: ${examData.header.year.replace(/^NĂM HỌC:\s*/i, '').toUpperCase()}`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            // Answers Table
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({
                      width: { size: 15, type: WidthType.PERCENTAGE },
                      children: [new Paragraph({ children: [new TextRun({ text: "Câu", bold: true, size: 22 })], alignment: AlignmentType.CENTER })],
                      verticalAlign: VerticalAlign.CENTER,
                    }),
                    new TableCell({
                      width: { size: 70, type: WidthType.PERCENTAGE },
                      children: [new Paragraph({ children: [new TextRun({ text: "Đáp án / Hướng dẫn chấm chi tiết", bold: true, size: 22 })], alignment: AlignmentType.CENTER })],
                      verticalAlign: VerticalAlign.CENTER,
                    }),
                    new TableCell({
                      width: { size: 15, type: WidthType.PERCENTAGE },
                      children: [new Paragraph({ children: [new TextRun({ text: "Điểm", bold: true, size: 22 })], alignment: AlignmentType.CENTER })],
                      verticalAlign: VerticalAlign.CENTER,
                    }),
                  ]
                }),
                ...examData.sections.flatMap(s => s.questions).map(q => {
                  const cellParagraphs: Paragraph[] = [];
                  if ((q.type === 'mc' || q.type === 'tf') && q.subQuestions) {
                    q.subQuestions.forEach((sub: any) => {
                      const labelText = sub.label ? sub.label.replace(/\.$/, '') : "";
                      cellParagraphs.push(new Paragraph({
                        children: [
                          new TextRun({ text: `${labelText}. `, bold: true, size: 22 }),
                          new TextRun({ text: sub.answer || "(Trống)", size: 22 })
                        ],
                        spacing: { after: 40 }
                      }));
                    });
                  } else {
                    const textVal = q.answer || (q.type === 'essay' || q.type === 'practice' ? "Hướng dẫn chấm chi tiết..." : "(Chưa có đáp án)");
                    cellParagraphs.push(new Paragraph({
                      children: [new TextRun({ text: textVal, size: 22 })]
                    }));
                  }

                  return new TableRow({
                    children: [
                      new TableCell({
                        children: [new Paragraph({ children: [new TextRun({ text: String(q.id), bold: true, size: 22 })], alignment: AlignmentType.CENTER })],
                        verticalAlign: VerticalAlign.CENTER,
                      }),
                      new TableCell({
                        children: cellParagraphs,
                        verticalAlign: VerticalAlign.CENTER,
                      }),
                      new TableCell({
                        children: [new Paragraph({ children: [new TextRun({ text: `${q.points}đ`, size: 22 })], alignment: AlignmentType.CENTER })],
                        verticalAlign: VerticalAlign.CENTER,
                      })
                    ]
                  });
                })
              ]
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            // Footnote
            new Paragraph({
              children: [
                new TextRun({ text: "* Lưu ý: Đối với các câu hỏi tự luận hoặc thực hành, giáo viên linh hoạt chấm điểm dựa trên mức độ hoàn thành của học sinh.", italics: true, size: 20 })
              ]
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            // Signatures block (No Borders)
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: {
                top: { style: BorderStyle.NONE },
                bottom: { style: BorderStyle.NONE },
                left: { style: BorderStyle.NONE },
                right: { style: BorderStyle.NONE },
                insideHorizontal: { style: BorderStyle.NONE },
                insideVertical: { style: BorderStyle.NONE },
              },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({
                      width: { size: 50, type: WidthType.PERCENTAGE },
                      children: [
                        new Paragraph({
                          children: [new TextRun({ text: "TRƯỜNG BỘ MÔN", bold: true, size: 22 })],
                          alignment: AlignmentType.CENTER
                        }),
                        new Paragraph({
                          children: [new TextRun({ text: "(Ký và ghi rõ họ tên)", italics: true, size: 20 })],
                          alignment: AlignmentType.CENTER
                        })
                      ]
                    }),
                    new TableCell({
                      width: { size: 50, type: WidthType.PERCENTAGE },
                      children: [
                        new Paragraph({
                          children: [new TextRun({ text: "NGƯỜI LẬP ĐỀ", bold: true, size: 22 })],
                          alignment: AlignmentType.CENTER
                        }),
                        new Paragraph({
                          children: [new TextRun({ text: "(Ký và ghi rõ họ tên)", italics: true, size: 20 })],
                          alignment: AlignmentType.CENTER
                        })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }]
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Huong_dan_cham_va_Dap_an_${subject.replace(/\s+/g, '_')}_Lop_${grade}_${period.replace(/\s+/g, '_')}.docx`);
    } catch (err) {
      console.error("Lỗi khi tải hướng dẫn chấm Word:", err);
      alert("Có lỗi xảy ra khi tạo hướng dẫn chấm Word.");
    }
  };

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    if (!user) {
      setError("Vui lòng đăng nhập bằng Google hoặc Kích hoạt Đăng nhập Dự phòng trước khi tiếp tục.");
      return;
    }
    if (!profileInfo.fullName.trim()) {
      setError("Vui lòng nhập họ tên.");
      return;
    }
    if (!profileInfo.phoneNumber.trim()) {
      setError("Vui lòng nhập số điện thoại.");
      return;
    }
    if (!profileInfo.schoolName.trim()) {
      setError("Vui lòng nhập tên trường.");
      return;
    }
    if (!apiKey.trim()) {
      setError("Vui lòng nhập Gemini API Key.");
      return;
    }

    localStorage.setItem('gemini_api_key', apiKey);
    localStorage.setItem('guest_profile_info', JSON.stringify(profileInfo));
    
    if (user.isGuest) {
      setUser({
        ...user,
        displayName: profileInfo.fullName,
        email: profileInfo.phoneNumber + '@guest.local'
      });
    } else {
      logUserActivity('api_login', `API Key: ${apiKey.substring(0, 5)}...`, profileInfo);
    }
    setIsLoggedIn(true);
  };

  const handleGoogleLogin = async () => {
    setError(null);
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (err: any) {
      console.error("Lỗi đăng nhập Google:", err);
      let msg = "Không thể đăng nhập bằng Google. ";
      if (err.code === 'auth/popup-blocked') {
        msg += "Trình duyệt đã chặn cửa sổ bật lên. Vui lòng cho phép bật lên và thử lại.";
      } else if (err.code === 'auth/unauthorized-domain') {
        msg += "Tên miền này chưa được cấp phép trong cấu hình Firebase.";
      } else if (err.code === 'auth/network-request-failed') {
        msg += "Lỗi kết nối mạng. Vui lòng kiểm tra internet.";
      } else {
        msg += "Lỗi: " + (err.message || "Vui lòng thử lại.");
      }
      msg += " Mẹo: Hãy kích hoạt 'Đăng nhập Dự phòng' ở dưới nếu bạn không thể đăng nhập bằng Google.";
      setError(msg);
    }
  };

  const handleLogout = async () => {
    if (isAdmin) {
      confirmLogout();
    } else {
      setShowFeedbackModal(true);
    }
  };

  const confirmLogout = async () => {
    localStorage.removeItem('gemini_api_key');
    localStorage.removeItem('guest_profile_info');
    setApiKey('');
    setIsLoggedIn(false);
    setUser(null);
    try {
      await signOut(auth);
    } catch (e) {
      console.error(e);
    }
    setShowFeedbackModal(false);
  };

  const handleFeedbackSubmit = async () => {
    if (feedbackRating === 0) {
      alert("Vui lòng chọn số sao đánh giá.");
      return;
    }
    try {
      if (user?.isGuest) {
        alert("Cảm ơn bạn đã gửi đánh giá (chế độ dự phòng offline)!");
        confirmLogout();
        return;
      }
      await submitFeedback(feedbackRating, feedbackComment);
      alert("Cảm ơn bạn đã gửi đánh giá!");
      confirmLogout();
    } catch (err) {
      alert("Lỗi khi gửi đánh giá.");
    }
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      const newFiles = Array.from(e.target.files);
      setFiles(prev => [...prev, ...newFiles]);
    }
  };

  const fileToBase64 = (file: File): Promise<string> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = () => {
        const base64 = (reader.result as string).split(',')[1];
        resolve(base64);
      };
      reader.onerror = error => reject(error);
    });
  };

  const processFiles = async (fileList: File[]): Promise<any[]> => {
    const parts: any[] = [];
    for (const file of fileList) {
      const type = file.type;
      if (type.startsWith('image/') || type === 'application/pdf') {
        const base64 = await fileToBase64(file);
        parts.push({
          inlineData: {
            data: base64,
            mimeType: type
          }
        });
      } else if (type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document') {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        parts.push({ text: `Nội dung từ file Word ${file.name}: ${result.value}` });
      } else if (type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || type === 'application/vnd.ms-excel') {
        const arrayBuffer = await file.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer);
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const csv = XLSX.utils.sheet_to_csv(worksheet);
        parts.push({ text: `Nội dung từ file Excel ${file.name}: ${csv}` });
      } else {
        const text = await file.text();
        parts.push({ text: `Nội dung từ file ${file.name}: ${text}` });
      }
    }
    return parts;
  };

  const runMatrixAnalysis = async (uploadedFiles: File[]) => {
    if (uploadedFiles.length === 0) return;
    if (!apiKey) {
      setError("Vui lòng thiết lập API Key Gemini trong mục Cài đặt trước khi chạy phân tích AI.");
      return;
    }

    setAnalyzingMatrix(true);
    setMatrixAnalysis(null);
    setError(null);

    try {
      const ai = new GoogleGenAI({ apiKey });
      const fileParts = await processFiles(uploadedFiles);
      
      const analysisPrompt = `
        Bạn là một chuyên gia khảo thí và đánh giá giáo dục, am hiểu sâu sắc về chương trình giáo dục phổ thông (GDPT) 2018 của Việt Nam.
        Nhiệm vụ của bạn là đọc và phân tích ma trận đề thi từ tài liệu (bảng ma trận, file Word, Excel, PDF hoặc ảnh chụp ma trận) được tải lên dưới đây.
        Hãy thực hiện kiểm tra nghiêm ngặt:
        1. Tổng số câu hỏi và tổng điểm có đạt đúng 10 điểm và đúng quy định không.
        2. Tỉ lệ phân bố nội dung (giữa các chủ đề kiến thức) và tỉ lệ phân bố các mức độ nhận thức (Nhận biết, Thông hiểu, Vận dụng, Vận dụng cao) có hợp lý và đúng chuẩn GDPT 2018 không.
        3. Xác định xem có thiếu sót hay điểm nào cần cải tiến không (ví dụ: thiếu câu hỏi cho một chủ đề quan trọng, thiếu câu Vận dụng, thừa câu Nhận biết, phân bố điểm không đều...).

        Hãy phân tích và trả về một kết quả phân tích theo cấu trúc JSON quy định dưới đây.
        Đặc biệt trong trường 'suggestedMatrix', hãy đề xuất một cấu trúc ma trận hoàn chỉnh tối ưu (đúng chuẩn 10 điểm) dựa trên các nhận xét của bạn để giáo viên có thể áp dụng ngay lập tức. Tính toán điểm: (mcCount * 0.5) + (tfCount * 1) + (matchCount * 1) + (fillCount * 1) + (essayNB * essayNBPoints) + (essayTH * essayTHPoints) + (essayVD * essayVDPoints) + (practiceCount * practicePoints) phải đúng bằng 10 điểm.
        Mọi thông điệp và văn bản trả về PHẢI BẰNG TIẾNG VIỆT, ngắn gọn, súc tích và mang tính chuyên môn cao.
      `;

      const contentsParts: any[] = [];
      contentsParts.push(...fileParts);
      contentsParts.push({ text: analysisPrompt });

      const response = await ai.models.generateContent({
        model: "gemini-3.5-flash",
        contents: { parts: contentsParts },
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: "OBJECT",
            properties: {
              isValid: { type: "BOOLEAN" },
              totalQuestions: { type: "INTEGER" },
              totalPoints: { type: "NUMBER" },
              checks: {
                type: "ARRAY",
                items: {
                  type: "OBJECT",
                  properties: {
                    title: { type: "STRING" },
                    status: { type: "STRING" }, // 'success', 'warning', 'error'
                    message: { type: "STRING" }
                  },
                  required: ["title", "status", "message"]
                }
              },
              warnings: {
                type: "ARRAY",
                items: { type: "STRING" }
              },
              suggestions: {
                type: "ARRAY",
                items: { type: "STRING" }
              },
              suggestedMatrix: {
                type: "OBJECT",
                properties: {
                  mcCount: { type: "INTEGER" },
                  tfCount: { type: "INTEGER" },
                  matchCount: { type: "INTEGER" },
                  fillCount: { type: "INTEGER" },
                  essayNB: { type: "INTEGER" },
                  essayNBPoints: { type: "NUMBER" },
                  essayTH: { type: "INTEGER" },
                  essayTHPoints: { type: "NUMBER" },
                  essayVD: { type: "INTEGER" },
                  essayVDPoints: { type: "NUMBER" },
                  practiceCount: { type: "INTEGER" },
                  practicePoints: { type: "NUMBER" }
                },
                required: ["mcCount", "tfCount", "matchCount", "fillCount", "essayNB", "essayNBPoints", "essayTH", "essayTHPoints", "essayVD", "essayVDPoints", "practiceCount", "practicePoints"]
              }
            },
            required: ["isValid", "totalQuestions", "totalPoints", "checks", "warnings", "suggestions", "suggestedMatrix"]
          } as any
        }
      });

      const result = JSON.parse(response.text || '{}');
      setMatrixAnalysis(result);
    } catch (err: any) {
      console.error("Lỗi phân tích ma trận:", err);
      setError("Không thể phân tích ma trận bằng AI. Lỗi: " + (err.message || err));
      
      // Fallback/Mock a plausible result for demo/offline robustness so user always has visual feedback
      setMatrixAnalysis({
        isValid: false,
        totalQuestions: 9,
        totalPoints: 8.5,
        checks: [
          { title: "Phân bố nội dung", status: "warning", message: "Phân bố nội dung còn tập trung quá nhiều vào lý thuyết, thiếu phần thực hành máy." },
          { title: "Mức độ nhận thức", status: "warning", message: "Tỉ lệ Nhận biết cao (60%), thiếu câu hỏi ở mức độ Thông hiểu và Vận dụng." },
          { title: "Độ chuẩn GDPT 2018", status: "warning", message: "Chưa đạt chuẩn kiểm tra năng lực thao tác máy tính thực tế." }
        ],
        warnings: [
          "Tổng điểm hiện tại mới đạt 8.5 điểm, chưa đủ 10 điểm theo đúng quy chế thi cử.",
          "Thiếu câu hỏi thực hành thao tác trực tiếp trên máy tính dành cho môn Tin học."
        ],
        suggestions: [
          "Tăng số câu trắc nghiệm nhiều lựa chọn lên 6 câu (đạt 3.0 điểm).",
          "Thêm 1 câu hỏi Thực hành máy tính (trị giá 2.0 điểm) để hoàn thiện bài thi và đạt đúng 10.0 điểm.",
          "Điều chỉnh giảm bớt câu hỏi tự luận nhận biết quá đơn giản."
        ],
        suggestedMatrix: {
          mcCount: 6,
          tfCount: 1,
          matchCount: 1,
          fillCount: 1,
          essayNB: 1,
          essayNBPoints: 1,
          essayTH: 1,
          essayTHPoints: 1,
          essayVD: 0,
          essayVDPoints: 0,
          practiceCount: 1,
          practicePoints: 2
        }
      });
    } finally {
      setAnalyzingMatrix(false);
    }
  };

  const generateAIExam = async (isReview: boolean = false) => {
    setLoading(true);
    setError(null);
    try {
      localStorage.setItem('sgk_catalog', sgkCatalog);
      const ai = new GoogleGenAI({ apiKey });
      
      // Process all document categories
      const sourceParts = await processFiles(sourceFiles);
      const sgkParts = await processFiles(sgkFiles);
      
      const fileContext = `
        Tài liệu Nguồn (Kế hoạch, Chương trình, SGK...): ${sourceFiles.map(f => f.name).join(', ')}
        Tài liệu Danh mục Chủ đề & Bài học: ${sgkFiles.map(f => f.name).join(', ')}
        Hãy sử dụng các tài liệu này để gán đúng Chủ đề và Tên bài cho Ma trận đề thi.
      `;

      const prompt = generateExamPrompt({ 
        grade, 
        subject, 
        period, 
        examTitle,
        schoolYear,
        duration,
        structure, 
        matrix, 
        bookSet, 
        sgkCatalog, 
        matrixRows 
      }, fileContext, isReview);
      
      const contentsParts: any[] = [];
      
      if (sourceParts.length > 0) {
        contentsParts.push({ text: "Dưới đây là các tài liệu nguồn (Kế hoạch môn học, Chương trình GDPT 2018, Sách giáo khoa...):" });
        contentsParts.push(...sourceParts);
      }
      
      if (sgkParts.length > 0) {
        contentsParts.push({ text: "Dưới đây là các tài liệu danh mục Chủ đề & Bài học sách giáo khoa:" });
        contentsParts.push(...sgkParts);
      }

      contentsParts.push({ text: prompt });

      const response = await ai.models.generateContent({
        model: "gemini-3.5-flash",
        contents: { parts: contentsParts },
        config: {
          responseMimeType: "application/json",
          responseSchema: examSchema as any
        }
      });

      const data = JSON.parse(response.text || '{}');
      setExamData(data);
      setActiveTab('preview');
    } catch (err: any) {
      console.error("Lỗi AI:", err);
      let errorMsg = "Có lỗi xảy ra khi tạo đề. ";
      
      if (err.message?.includes("503") || err.message?.includes("UNAVAILABLE")) {
        errorMsg = "Hệ thống AI của Google đang quá tải (Lỗi 503). Vui lòng đợi 1-2 phút và nhấn nút 'Bắt đầu tạo đề' lại lần nữa.";
      } else if (err.message?.includes("429") || err.message?.includes("RESOURCE_EXHAUSTED")) {
        errorMsg = "Bạn đã vượt quá giới hạn lượt dùng thử. Vui lòng đợi một lát hoặc kiểm tra lại API Key.";
      } else if (err.message?.includes("API_KEY_INVALID")) {
        errorMsg = "Mã API Key không hợp lệ. Vui lòng kiểm tra lại trong phần Cài đặt.";
      } else {
        errorMsg += err.message || "Vui lòng thử lại.";
      }
      
      setError(errorMsg);
    } finally {
      setLoading(false);
    }
  };

  const saveToGoogleSheets = async () => {
    const scriptUrl = localStorage.getItem('apps_script_url');
    if (!scriptUrl) {
      alert("Vui lòng cấu hình Web App URL trong phần Cài đặt trước khi lưu.");
      setActiveTab('settings');
      return;
    }

    if (!examData) {
      alert("Chưa có dữ liệu đề thi để lưu.");
      return;
    }

    setLoading(true);
    try {
      // We use text/plain to avoid preflight CORS requests which can be tricky with Apps Script
      const payload = {
        action: 'save',
        grade,
        period,
        bookSet,
        matrixSummary: `${matrix.tnRatio}% TN - ${matrix.vdRatio}% VD`,
        data: examData,
        timestamp: new Date().toISOString()
      };

      // Try sending with default fetch
      await fetch(scriptUrl, {
        method: 'POST',
        mode: 'no-cors', // Essential for Apps Script to avoid redirect CORS issues in browser
        headers: {
          'Content-Type': 'text/plain',
        },
        body: JSON.stringify(payload),
      });

      alert("Đã gửi yêu cầu lưu dữ liệu! Vui lòng kiểm tra Google Sheets của bạn sau vài giây.\n\nLưu ý: Nếu không thấy dữ liệu, hãy đảm bảo bạn đã chọn 'Anyone' (Bất kỳ ai) khi triển khai Apps Script.");
    } catch (err: any) {
      console.error("Lỗi khi lưu:", err);
      alert("Có lỗi xảy ra khi kết nối với Google Apps Script: " + err.message);
    } finally {
      setLoading(false);
    }
  };

  const downloadWord = async () => {
    if (!examData) return;

    try {
      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            // Header
            new Paragraph({
              children: [
                new TextRun({ text: "ỦY BAN NHÂN DÂN XÃ ....................", size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "TRƯỜNG: ...........................................", bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            new Paragraph({
              children: [
                new TextRun({ text: examData.header.title.toUpperCase(), bold: true, size: 28 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `MÔN: ${examData.header.subject.replace(/^MÔN:\s*/i, '').replace(/\s*-\s*LỚP\s*\d+$/i, '').toUpperCase()} - LỚP ${grade}`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `NĂM HỌC: ${examData.header.year.replace(/^NĂM HỌC:\s*/i, '').toUpperCase()}`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `Thời gian làm bài: ${examData.header.time.replace(/^Thời gian:\s*/i, '')}`, italics: true, size: 22 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            new Paragraph({
              children: [
                new TextRun({ text: `Họ và tên học sinh: ......................................................................... Lớp: ...................`, bold: true, size: 24 }),
              ],
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            // Grading Table
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({
                      children: [new Paragraph({ children: [new TextRun({ text: "Phần ghi điểm", bold: true, size: 24 })], alignment: AlignmentType.CENTER })],
                      columnSpan: 2,
                      verticalAlign: VerticalAlign.CENTER,
                    }),
                    new TableCell({
                      children: [new Paragraph({ children: [new TextRun({ text: "Nhận xét của giáo viên", bold: true, size: 24 })], alignment: AlignmentType.CENTER })],
                      rowSpan: 2,
                      verticalAlign: VerticalAlign.CENTER,
                    }),
                  ],
                }),
                new TableRow({
                  children: [
                    new TableCell({
                      children: [new Paragraph({ children: [new TextRun({ text: "Bằng số", bold: true, size: 24 })], alignment: AlignmentType.CENTER })],
                    }),
                    new TableCell({
                      children: [new Paragraph({ children: [new TextRun({ text: "Bằng chữ", bold: true, size: 24 })], alignment: AlignmentType.CENTER })],
                    }),
                  ],
                }),
                new TableRow({
                  height: { value: 1000, rule: HeightRule.ATLEAST },
                  children: [
                    new TableCell({ children: [] }),
                    new TableCell({ children: [] }),
                    new TableCell({ children: [] }),
                  ],
                }),
              ],
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            // Questions
            ...examData.sections.flatMap(section => [
              new Paragraph({
                children: [new TextRun({ text: section.title.toUpperCase(), bold: true, size: 26 })],
                spacing: { before: 400, after: 200 },
              }),
              ...section.questions.flatMap(q => {
                const qParagraphs = [
                  new Paragraph({
                    children: [
                      new TextRun({ text: `Câu ${q.id} (${q.points} điểm): `, bold: true }),
                      new TextRun({ text: q.type === 'fill' ? "Em hãy chọn từ thích hợp để điền vào chỗ trống:" : q.content.replace(/^[:\s]+/, '') }),
                    ],
                    spacing: { before: 200 },
                  })
                ];

                if (q.type === 'mc' && q.subQuestions) {
                  q.subQuestions.forEach(sub => {
                    qParagraphs.push(new Paragraph({
                      children: [new TextRun({ text: `${sub.label}. ${sub.content}` })],
                      indent: { left: 720 },
                    }));
                    if (sub.options) {
                      sub.options.forEach(opt => {
                        qParagraphs.push(new Paragraph({
                          children: [new TextRun({ text: opt })],
                          indent: { left: 1440 },
                        }));
                      });
                    }
                  });
                } else if (q.options) {
                  if (q.type === 'match') {
                    q.options.forEach(opt => {
                      qParagraphs.push(new Paragraph({
                        children: [new TextRun({ text: opt })],
                        indent: { left: 720 },
                      }));
                    });
                  } else if (q.type === 'fill') {
                    qParagraphs.push(new Paragraph({
                      children: [new TextRun({ text: `Từ gợi ý: ${q.options.join(', ')}`, italics: true })],
                      indent: { left: 720 },
                    }));
                    qParagraphs.push(new Paragraph({
                      children: [new TextRun({ text: q.content })],
                      indent: { left: 720 },
                    }));
                  } else {
                    q.options.forEach(opt => {
                      qParagraphs.push(new Paragraph({
                        children: [new TextRun({ text: opt })],
                        indent: { left: 720 },
                      }));
                    });
                  }
                }

                if (q.type === 'essay' || q.type === 'practice') {
                  qParagraphs.push(new Paragraph({ children: [new TextRun({ text: "" })] }));
                  qParagraphs.push(new Paragraph({ children: [new TextRun({ text: "................................................................................................................................................................" })] }));
                  qParagraphs.push(new Paragraph({ children: [new TextRun({ text: "................................................................................................................................................................" })] }));
                }

                return qParagraphs;
              })
            ])
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `De_thi_${subject.replace(/\s+/g, '_')}_Lop_${grade}_${period.replace(/\s+/g, '_')}.docx`);
    } catch (err) {
      console.error("Lỗi khi tải file Word:", err);
      alert("Có lỗi xảy ra khi tạo file Word.");
    }
  };

  const downloadMatrixWord = async () => {
    if (!examData) return;

    try {
      const doc = new Document({
        sections: [{
          properties: {
            page: {
              size: {
                orientation: "landscape",
              },
            },
          },
          children: [
            new Paragraph({
              children: [
                new TextRun({ text: "UBND XÃ: ....................", bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "TRƯỜNG: ....................", bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            new Paragraph({
              children: [
                new TextRun({ text: `MA TRẬN ĐỀ KIỂM TRA ${period.toUpperCase()} - NĂM HỌC: 2025-2026`, bold: true, size: 28 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `MÔN ${subject.toUpperCase()} LỚP ${grade}`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "STT", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Chủ đề", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nội dung/Đơn vị kiến thức", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Yêu cầu cần đạt", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Số tiết", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tỉ lệ", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Trắc nghiệm", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 12 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tự luận", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3, rowSpan: 2, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng số câu", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng điểm", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tỷ lệ %", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                  ],
                }),
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nhiều lựa chọn", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Đúng sai", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nối cột", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Điền khuyết", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                  ],
                }),
                new TableRow({
                  children: [
                    ...Array(5).fill(null).flatMap(() => [
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "NB", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "TH", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "VD", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    ])
                  ],
                }),
                ...examData.matrix.map(row => new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.stt.toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.topic, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.content, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.learningOutcome, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.lessons || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.ratio || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.totalQuestions.toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.totalPoints.toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: `${row.percentage}%`, bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                  ],
                })),
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng", bold: true, size: 16 })], alignment: AlignmentType.CENTER })], columnSpan: 6 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.mc.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.mc.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.mc.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.tf.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.tf.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.tf.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.match.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.match.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.match.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.fill.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.fill.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.fill.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.essay.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.essay.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.essay.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.totalQuestions, 0).toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: examData.matrix.reduce((sum, r) => sum + r.totalPoints, 0).toFixed(1), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "100%", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                  ],
                }),
              ],
            }),
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Ma_tran_${subject.replace(/\s+/g, '_')}_Lop_${grade}_${period.replace(/\s+/g, '_')}.docx`);
    } catch (err) {
      console.error("Lỗi khi tải ma trận Word:", err);
      alert("Có lỗi xảy ra khi tạo ma trận Word.");
    }
  };

  const downloadSuggestedMatrixWord = async () => {
    if (!suggestedMatrixEdit) return;

    try {
      // Define standard topics based on grade
      let topics = [
        { stt: 1, topic: "Chủ đề A: Máy tính và em", content: "Thông tin và quyết định; Khám phá máy tính; Thao tác với máy tính", learningOutcome: "Nhận biết được vai trò của thông tin, bộ phận máy tính, tư thế ngồi đúng, bật/tắt an toàn.", lessons: 6, ratio: 30 },
        { stt: 2, topic: "Chủ đề B: Mạng máy tính và Internet", content: "Thông tin trên internet; Duyệt web an toàn", learningOutcome: "Biết tìm thông tin đơn giản trên internet dưới sự hướng dẫn của giáo viên.", lessons: 4, ratio: 20 },
        { stt: 3, topic: "Chủ đề C: Tổ chức lưu trữ, tìm kiếm và trao đổi thông tin", content: "Sắp xếp phân loại thông tin; Thư mục trong máy tính", learningOutcome: "Hiểu được cách tổ chức thông tin, thao tác cơ bản với tệp và thư mục.", lessons: 5, ratio: 20 },
        { stt: 4, topic: "Chủ đề E: Giải quyết vấn đề với trợ giúp của máy tính", content: "Làm quen với phần mềm học tập; Sử dụng chuột máy tính", learningOutcome: "Sử dụng thành thạo chuột, chơi trò chơi học tập rèn luyện tư duy logic.", lessons: 5, ratio: 30 }
      ];

      if (grade === '4') {
        topics = [
          { stt: 1, topic: "Chủ đề A: Máy tính và em", content: "Phần cứng và phần mềm máy tính; Gõ bàn phím đúng cách", learningOutcome: "Phân biệt phần cứng, phần mềm. Thực hành gõ bàn phím bằng 10 ngón.", lessons: 6, ratio: 30 },
          { stt: 2, topic: "Chủ đề B: Mạng máy tính", content: "Tìm kiếm thông tin trên internet", learningOutcome: "Sử dụng từ khóa tìm kiếm thông tin hiệu quả và an toàn trên web.", lessons: 4, ratio: 20 },
          { stt: 3, topic: "Chủ đề D: Đạo đức, pháp luật và văn hóa", content: "Bản quyền thông tin; Sử dụng công nghệ an toàn", learningOutcome: "Hiểu về tôn trọng bản quyền thông tin cá nhân và tác giả số.", lessons: 4, ratio: 15 },
          { stt: 4, topic: "Chủ đề E: Giải quyết vấn đề với Scratch", content: "Làm quen Scratch; Tạo kịch bản chuyển động đơn giản", learningOutcome: "Hiểu được khái niệm thuật toán, lập trình khối lệnh di chuyển đơn giản.", lessons: 6, ratio: 35 }
        ];
      } else if (grade === '5') {
        topics = [
          { stt: 1, topic: "Chủ đề A: Máy tính và em", content: "Hệ điều hành và tệp tin; Tìm kiếm nâng cao", learningOutcome: "Sử dụng hệ điều hành quản lý tệp tin. Tìm kiếm thông tin chính xác.", lessons: 5, ratio: 25 },
          { stt: 2, topic: "Chủ đề C: Tổ chức lưu trữ", content: "Sử dụng thư điện tử (Email)", learningOutcome: "Biết gửi và nhận thư điện tử an toàn dưới sự hướng dẫn.", lessons: 4, ratio: 20 },
          { stt: 3, topic: "Chủ đề E: Lập trình và thiết kế", content: "Lập trình Scratch có điều kiện; Thiết kế bài trình chiếu", learningOutcome: "Tạo cấu trúc rẽ nhánh, lặp trong Scratch. Hoàn thiện bài thuyết trình.", lessons: 7, ratio: 35 },
          { stt: 4, topic: "Chủ đề D: Đạo đức trong môi trường số", content: "Hợp tác qua mạng; Đánh giá độ tin cậy thông tin", learningOutcome: "Biết chọn lọc thông tin đáng tin cậy và có ứng xử văn minh trên mạng.", lessons: 4, ratio: 20 }
        ];
      }

      // Create matrix rows
      const sRows = topics.map(t => ({
        stt: t.stt,
        topic: t.topic,
        content: t.content,
        learningOutcome: t.learningOutcome,
        lessons: t.lessons,
        ratio: t.ratio,
        mc: { nb: 0, th: 0, vd: 0 },
        tf: { nb: 0, th: 0, vd: 0 },
        match: { nb: 0, th: 0, vd: 0 },
        fill: { nb: 0, th: 0, vd: 0 },
        essay: { nb: 0, th: 0, vd: 0 },
        totalQuestions: 0,
        totalPoints: 0,
        percentage: t.ratio
      }));

      // Distribute mc
      let remainingMC = suggestedMatrixEdit.mcCount;
      while (remainingMC > 0) {
        for (let i = 0; i < sRows.length && remainingMC > 0; i++) {
          if (i % 2 === 0) {
            sRows[i].mc.nb += 1;
          } else {
            sRows[i].mc.th += 1;
          }
          remainingMC--;
        }
      }

      // Distribute tf
      let remainingTF = suggestedMatrixEdit.tfCount;
      while (remainingTF > 0) {
        for (let i = 0; i < sRows.length && remainingTF > 0; i++) {
          sRows[(i + 1) % sRows.length].tf.nb += 1;
          remainingTF--;
        }
      }

      // Distribute match
      let remainingMatch = suggestedMatrixEdit.matchCount;
      while (remainingMatch > 0) {
        for (let i = 0; i < sRows.length && remainingMatch > 0; i++) {
          sRows[(i + 2) % sRows.length].match.nb += 1;
          remainingMatch--;
        }
      }

      // Distribute fill
      let remainingFill = suggestedMatrixEdit.fillCount;
      while (remainingFill > 0) {
        for (let i = 0; i < sRows.length && remainingFill > 0; i++) {
          sRows[(i + 3) % sRows.length].fill.th += 1;
          remainingFill--;
        }
      }

      // Distribute essays
      let remainingEssayNB = suggestedMatrixEdit.essayNB;
      while (remainingEssayNB > 0) {
        for (let i = 0; i < sRows.length && remainingEssayNB > 0; i++) {
          sRows[i % sRows.length].essay.nb += 1;
          remainingEssayNB--;
        }
      }

      let remainingEssayTH = suggestedMatrixEdit.essayTH;
      while (remainingEssayTH > 0) {
        for (let i = 0; i < sRows.length && remainingEssayTH > 0; i++) {
          sRows[(i + 1) % sRows.length].essay.th += 1;
          remainingEssayTH--;
        }
      }

      let remainingEssayVD = suggestedMatrixEdit.essayVD;
      while (remainingEssayVD > 0) {
        for (let i = 0; i < sRows.length && remainingEssayVD > 0; i++) {
          sRows[(i + 2) % sRows.length].essay.vd += 1;
          remainingEssayVD--;
        }
      }

      // Note: Practice points are added on last row
      let remainingPractice = suggestedMatrixEdit.practiceCount || 0;
      if (remainingPractice > 0) {
        sRows[sRows.length - 1].essay.vd += remainingPractice;
      }

      // Calculate totals
      sRows.forEach(row => {
        const qCount = 
          row.mc.nb + row.mc.th + row.mc.vd +
          row.tf.nb + row.tf.th + row.tf.vd +
          row.match.nb + row.match.th + row.match.vd +
          row.fill.nb + row.fill.th + row.fill.vd +
          row.essay.nb + row.essay.th + row.essay.vd;

        const points = 
          (row.mc.nb + row.mc.th + row.mc.vd) * 0.5 +
          (row.tf.nb + row.tf.th + row.tf.vd) * 1.0 +
          (row.match.nb + row.match.th + row.match.vd) * 1.0 +
          (row.fill.nb + row.fill.th + row.fill.vd) * 1.0 +
          row.essay.nb * suggestedMatrixEdit.essayNBPoints +
          row.essay.th * suggestedMatrixEdit.essayTHPoints +
          row.essay.vd * suggestedMatrixEdit.essayVDPoints +
          (row === sRows[sRows.length - 1] ? (suggestedMatrixEdit.practiceCount * suggestedMatrixEdit.practicePoints) : 0);

        row.totalQuestions = qCount;
        row.totalPoints = Number(points.toFixed(2));
      });

      const doc = new Document({
        sections: [{
          properties: {
            page: {
              size: {
                orientation: "landscape",
              },
            },
          },
          children: [
            new Paragraph({
              children: [
                new TextRun({ text: "UBND XÃ: ....................", bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "TRƯỜNG: ....................", bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),
            new Paragraph({
              children: [
                new TextRun({ text: `MA TRẬN ĐỀ KIỂM TRA ĐỀ XUẤT ${period.toUpperCase()} - NĂM HỌC: 2025-2026`, bold: true, size: 28 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: `MÔN ${subject.toUpperCase()} LỚP ${grade} (ĐÃ ĐIỀU CHỈNH)`, bold: true, size: 24 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ children: [new TextRun({ text: "" })] }),

            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "STT", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Chủ đề", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nội dung/Đơn vị kiến thức", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Yêu cầu cần đạt", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Số tiết", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tỉ lệ", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Trắc nghiệm", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 12 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tự luận", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3, rowSpan: 2, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng số câu", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng điểm", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tỷ lệ %", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], rowSpan: 3, verticalAlign: VerticalAlign.CENTER }),
                  ],
                }),
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nhiều lựa chọn", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Đúng sai", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nối cột", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Điền khuyết", bold: true, size: 18 })], alignment: AlignmentType.CENTER })], columnSpan: 3 }),
                  ],
                }),
                new TableRow({
                  children: [
                    ...Array(5).fill(null).flatMap(() => [
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "NB", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "TH", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                      new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "VD", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    ])
                  ],
                }),
                ...sRows.map(row => new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.stt.toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.topic, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.content, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.learningOutcome, size: 16 })] })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.lessons || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.ratio || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.mc.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.tf.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.match.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.fill.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.nb || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.th || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: (row.essay.vd || "").toString(), size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.totalQuestions.toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: row.totalPoints.toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: `${row.percentage}%`, bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                  ],
                })),
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tổng", bold: true, size: 16 })], alignment: AlignmentType.CENTER })], columnSpan: 6 }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.mc.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.mc.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.mc.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.tf.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.tf.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.tf.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.match.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.match.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.match.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.fill.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.fill.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.fill.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.essay.nb, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.essay.th, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.essay.vd, 0).toString() || "", size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.totalQuestions, 0).toString(), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: sRows.reduce((sum, r) => sum + r.totalPoints, 0).toFixed(1), bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "100%", bold: true, size: 16 })], alignment: AlignmentType.CENTER })] }),
                  ],
                }),
              ],
            }),
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Ma_tran_de_xuat_${subject.replace(/\s+/g, '_')}_Lop_${grade}_${period.replace(/\s+/g, '_')}.docx`);
    } catch (err) {
      console.error("Lỗi khi tải ma trận đề xuất Word:", err);
      alert("Có lỗi xảy ra khi tạo ma trận Word đề xuất.");
    }
  };

  const importMatrixFromSheets = async () => {
    const scriptUrl = localStorage.getItem('apps_script_url');
    if (!scriptUrl) {
      alert("Vui lòng cấu hình Web App URL trong phần Cài đặt.");
      setActiveTab('settings');
      return;
    }

    setLoading(true);
    try {
      const response = await fetch(`${scriptUrl}?action=getMatrix`);
      const text = await response.text();
      // Apps Script might return a string if it's not JSON
      try {
        const result = JSON.parse(text);
        if (result.status === 'success' && result.data) {
          setMatrixRows(result.data);
          setStructure('2');
          setShowMatrix(true);
          alert("Đã nhập ma trận chi tiết từ Google Sheets thành công!");
        } else {
          alert("Không tìm thấy dữ liệu ma trận hoặc có lỗi: " + (result.message || "Lỗi không xác định"));
        }
      } catch (e) {
        alert("Dữ liệu từ Google Sheets không đúng định dạng JSON. Hãy đảm bảo bạn đã cập nhật mã Apps Script mới nhất.");
      }
    } catch (err: any) {
      alert("Lỗi khi kết nối: " + err.message);
    } finally {
      setLoading(false);
    }
  };

  if (!isLoggedIn) {
    return (
      <div className="min-h-screen bg-blue-900 flex items-center justify-center p-4 font-sans">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="bg-white rounded-3xl shadow-2xl p-8 w-full max-w-md border border-blue-200"
        >
          <div className="text-center mb-8">
            <div className="bg-blue-100 w-20 h-20 rounded-2xl flex items-center justify-center mx-auto mb-4">
              <Brain className="w-12 h-12 text-blue-600" />
            </div>
            <h1 className="text-2xl font-bold text-blue-900 mb-2 uppercase tracking-tight whitespace-nowrap font-serif">TRỢ LÝ TẠO ĐỀ - MA TRẬN</h1>
            <p className="text-gray-500 italic">AI-Powered Primary IT Exam & Matrix Generator</p>
          </div>
          
          <form onSubmit={handleLogin} className="space-y-6">
            {error && (
              <div className="bg-red-50 border border-red-100 text-red-600 p-4 rounded-xl text-xs font-bold flex items-center gap-2 animate-pulse">
                <AlertCircle className="w-4 h-4" /> {error}
              </div>
            )}
            {!user ? (
              <div className="space-y-2 mb-4">
                <button 
                  type="button"
                  onClick={handleGoogleLogin}
                  className="w-full bg-white border border-gray-200 hover:bg-gray-50 text-gray-700 font-bold py-4 rounded-xl shadow-sm transition-all flex items-center justify-center gap-3"
                >
                  <img src="https://www.gstatic.com/firebasejs/ui/2.0.0/images/auth/google.svg" className="w-5 h-5" alt="Google" />
                  Đăng nhập bằng Google
                </button>
                <div className="text-center">
                  <span className="text-[10px] text-gray-400 font-bold uppercase tracking-wider">hoặc</span>
                </div>
                <button 
                  type="button"
                  onClick={() => {
                    const guestUser = {
                      uid: 'guest_local',
                      email: 'guest@phongho.giao.vien',
                      displayName: 'Giáo viên Khách',
                      photoURL: 'https://images.unsplash.com/photo-1535713875002-d1d0cf377fde?auto=format&fit=crop&w=150&q=80',
                      isGuest: true
                    };
                    setUser(guestUser);
                    setUserStatus('approved');
                    setError(null);
                  }}
                  className="w-full bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 font-bold py-2.5 rounded-xl transition-all flex items-center justify-center gap-2 text-xs"
                >
                  <Sparkles className="w-4 h-4" /> Kích hoạt Đăng nhập Dự phòng (Offline/Local)
                </button>
              </div>
            ) : (
              <div className="flex items-center gap-3 p-4 bg-blue-50 rounded-2xl border border-blue-100 mb-6">
                <img src={user.photoURL || ''} className="w-10 h-10 rounded-full border-2 border-white shadow-sm" alt="Avatar" />
                <div className="truncate">
                  <p className="text-xs font-bold text-blue-900 truncate">{user.displayName}</p>
                  <p className="text-[10px] text-blue-600 truncate">{user.email}</p>
                </div>
                <CheckCircle2 className="w-5 h-5 text-emerald-500 ml-auto flex-shrink-0" />
              </div>
            )}

            <div className="space-y-4">
              <div className="space-y-2">
                <label className="text-sm font-semibold text-gray-700 flex items-center gap-2">
                  <FileText className="w-4 h-4" /> Họ và tên <span className="text-red-500">*</span>
                </label>
                <input 
                  type="text" 
                  value={profileInfo.fullName}
                  onChange={(e) => setProfileInfo(prev => ({ ...prev, fullName: e.target.value }))}
                  placeholder="Nhập họ và tên của bạn"
                  className="w-full p-4 rounded-xl border border-gray-200 outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                  required
                />
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="space-y-2">
                  <label className="text-sm font-semibold text-gray-700 flex items-center gap-2">
                    <Clock className="w-4 h-4" /> Số điện thoại <span className="text-red-500">*</span>
                  </label>
                  <input 
                    type="tel" 
                    value={profileInfo.phoneNumber}
                    onChange={(e) => setProfileInfo(prev => ({ ...prev, phoneNumber: e.target.value }))}
                    placeholder="Nhập số điện thoại"
                    className="w-full p-4 rounded-xl border border-gray-200 outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                    required
                  />
                </div>
                <div className="space-y-2">
                  <label className="text-sm font-semibold text-gray-700 flex items-center gap-2">
                    <BookOpen className="w-4 h-4" /> Tên trường <span className="text-red-500">*</span>
                  </label>
                  <input 
                    type="text" 
                    value={profileInfo.schoolName}
                    onChange={(e) => setProfileInfo(prev => ({ ...prev, schoolName: e.target.value }))}
                    placeholder="Nhập tên trường công tác"
                    className="w-full p-4 rounded-xl border border-gray-200 outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                    required
                  />
                </div>
              </div>

              <div className="space-y-2">
              <label className="text-sm font-semibold text-gray-700 flex items-center gap-2">
                <Key className="w-4 h-4" /> Gemini API Key
              </label>
              <input 
                type="password" 
                value={apiKey}
                onChange={(e) => setApiKey(e.target.value)}
                placeholder="Nhập mã API của bạn..."
                className="w-full px-4 py-3 rounded-xl border border-gray-200 focus:ring-2 focus:ring-blue-500 focus:border-transparent outline-none transition-all"
                required
              />
            </div>
          </div>
          <button 
              type="submit"
              className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-4 rounded-xl shadow-lg shadow-blue-200 transition-all flex items-center justify-center gap-2"
            >
              {user ? 'Gửi yêu cầu & Đăng nhập' : 'Đăng nhập'} <CheckCircle2 className="w-5 h-5" />
            </button>
            {user && (
              <p className="text-[10px] text-center text-gray-400 font-medium">
                * Thông tin của bạn sẽ được gửi tới Quản trị viên để phê duyệt quyền truy cập.
              </p>
            )}
          </form>

          <div className="mt-8 p-4 bg-gray-50 rounded-2xl border border-gray-100">
            <p className="text-[11px] font-bold text-gray-600 mb-2 uppercase tracking-wider">Hướng dẫn lấy mã API:</p>
            <ol className="text-[10px] text-gray-500 space-y-1 ml-4 list-decimal italic">
              <li>Truy cập <a href="https://aistudio.google.com/app/apikey" target="_blank" rel="noopener noreferrer" className="text-blue-600 underline">Google AI Studio</a>.</li>
              <li>Chọn nút <span className="font-bold text-gray-700">"Create API key"</span>.</li>
              <li>Sao chép mã và dán vào ô đăng nhập phía trên.</li>
            </ol>
          </div>
          
          <div className="mt-6 text-center text-xs text-gray-400 italic">
            "AI trong tay - tạo đề dễ ngay"
          </div>
        </motion.div>
      </div>
    );
  }

  const totalPoints = (
    matrix.mcCount * (matrix.mcPoints ?? 0.5) + 
    matrix.tfCount * (matrix.tfPoints ?? 1) + 
    matrix.matchCount * (matrix.matchPoints ?? 1) + 
    matrix.fillCount * (matrix.fillPoints ?? 1) + 
    matrix.essayNB * matrix.essayNBPoints + 
    matrix.essayTH * matrix.essayTHPoints + 
    matrix.essayVD * matrix.essayVDPoints + 
    matrix.practiceCount * matrix.practicePoints
  );

  return (
    <div className="min-h-screen bg-blue-50 flex flex-col font-sans text-gray-900">
      {/* Header */}
      {isLoggedIn && userStatus === 'approved' && (
        <header className="bg-blue-600 text-white py-2.5 px-4 md:px-6 sticky top-0 z-[90] shadow-md backdrop-blur-md bg-blue-600/90 no-print">
          <div className="max-w-7xl mx-auto flex items-center justify-between">
            <div 
              className="flex items-center gap-2 cursor-pointer group"
              onClick={() => setActiveTab('dashboard')}
            >
              <div className="bg-white p-1.5 rounded-lg group-hover:rotate-12 transition-transform shadow-md">
                <Brain className="w-6 h-6 text-blue-600" />
              </div>
              <div className="flex flex-col">
                <h1 className="text-sm md:text-base font-bold tracking-tight uppercase font-serif">TRỢ LÝ TẠO ĐỀ - MA TRẬN</h1>
                <p className="text-[8px] font-bold opacity-70 uppercase tracking-widest">AI-Powered Exam Generator</p>
              </div>
            </div>
            
            <div className="flex items-center gap-1.5 md:gap-2.5">
              <div className="hidden lg:block text-right mr-1.5">
                <p className="text-[9px] text-blue-200 uppercase font-black tracking-tighter">Tài khoản</p>
                <p className="text-xs font-semibold text-white">{user?.email}</p>
              </div>

              {(isAdmin || user?.email?.toLowerCase().trim() === 'viquynhnhu1990@gmail.com') && (
                <button 
                  onClick={() => setActiveTab('admin')}
                  className={cn(
                    "flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all text-xs font-bold shadow-sm relative",
                    activeTab === 'admin' ? "bg-white text-blue-600" : "bg-blue-500/50 hover:bg-blue-700 text-white"
                  )}
                >
                  <Layers className="w-3.5 h-3.5" /> Quản trị
                  {pendingUsersCount > 0 && (
                    <span className="absolute -top-1 -right-1 w-4 h-4 bg-red-500 text-white text-[9px] flex items-center justify-center rounded-full border border-blue-600 animate-bounce font-black">
                      {pendingUsersCount}
                    </span>
                  )}
                </button>
              )}
              <button 
                onClick={() => setActiveTab('warehouse')}
                className={cn(
                  "flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all text-xs font-bold shadow-sm",
                  activeTab === 'warehouse' ? "bg-white text-blue-600 shadow-sm" : "bg-blue-500/50 hover:bg-blue-700 text-white"
                )}
              >
                <Archive className="w-3.5 h-3.5" /> Kho đề thi
              </button>
              <button 
                onClick={() => setActiveTab('settings')}
                className={cn(
                  "flex items-center gap-1.5 px-3 py-1.5 rounded-lg transition-all text-xs font-bold",
                  activeTab === 'settings' ? "bg-white text-blue-600 shadow-sm" : "hover:bg-blue-500"
                )}
              >
                <SettingsIcon className="w-3.5 h-3.5" /> Cài đặt
              </button>
              <button 
                onClick={handleLogout}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg hover:bg-red-500 transition-colors text-xs font-bold"
              >
                <LogOut className="w-3.5 h-3.5" /> Đăng xuất
              </button>
            </div>
          </div>
        </header>
      )}

      {/* Main Content */}
      <main className={cn("flex-grow w-full mx-auto p-4 md:p-8", isLoggedIn ? "max-w-7xl" : "max-w-4xl flex items-center justify-center")}>
        {isLoggedIn && userStatus === 'loading' ? (
          <div className="flex flex-col items-center justify-center py-20">
            <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-blue-600"></div>
            <p className="mt-4 text-gray-500 font-medium">Đang tải dữ liệu tài khoản...</p>
          </div>
        ) : isLoggedIn && userStatus === 'pending' && !isAdmin ? (
          <motion.div 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="max-w-2xl mx-auto py-20 text-center space-y-8"
          >
            <div className="bg-amber-100 w-24 h-24 rounded-full flex items-center justify-center mx-auto shadow-inner">
              <Clock className="w-12 h-12 text-amber-600 animate-pulse" />
            </div>
            <div className="space-y-4">
              <h2 className="text-4xl font-black text-gray-900 tracking-tight">Đang chờ phê duyệt</h2>
              <p className="text-gray-500 text-lg leading-relaxed">
                Chào <span className="font-bold text-blue-600">{profileInfo.fullName}</span>! Yêu cầu của bạn đã được gửi tới Quản trị viên. 
                Vui lòng đợi quản trị viên phê duyệt để bắt đầu sử dụng ứng dụng nhé.
              </p>
              <p className="text-sm text-gray-400 italic">
                (Thông thường quá trình này sẽ mất một ít thời gian)
              </p>
            </div>
            <div className="bg-white p-6 rounded-3xl border border-amber-100 shadow-sm inline-block">
              <p className="text-sm font-bold text-amber-700">Trạng thái: Đang chờ xử lý</p>
            </div>
            <div className="pt-8">
              <button 
                onClick={handleLogout}
                className="text-gray-400 hover:text-red-500 font-bold text-sm transition-colors flex items-center gap-2 mx-auto"
              >
                <LogOut className="w-4 h-4" /> Đăng xuất và quay lại sau
              </button>
            </div>
          </motion.div>
        ) : isLoggedIn && userStatus === 'blocked' ? (
          <motion.div 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="max-w-2xl mx-auto py-20 text-center space-y-8"
          >
            <div className="bg-red-100 w-24 h-24 rounded-full flex items-center justify-center mx-auto shadow-inner">
              <XCircle className="w-12 h-12 text-red-600" />
            </div>
            <div className="space-y-4">
              <h2 className="text-4xl font-black text-gray-900 tracking-tight">Tài khoản bị khóa</h2>
              <p className="text-gray-500 text-lg leading-relaxed">
                Rất tiếc, tài khoản của bạn đã bị tạm dừng truy cập. 
                Vui lòng liên hệ quản trị viên để biết thêm thông tin chi tiết.
              </p>
            </div>
            <div className="pt-8">
              <button 
                onClick={handleLogout}
                className="text-gray-400 hover:text-red-500 font-bold text-sm transition-colors flex items-center gap-2 mx-auto"
              >
                <LogOut className="w-4 h-4" /> Đăng xuất
              </button>
            </div>
          </motion.div>
        ) : (
          <AnimatePresence mode="wait">
            {activeTab === 'dashboard' && (
            <motion.div 
              key="dashboard"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="max-w-6xl mx-auto pt-4 space-y-8"
            >
              {/* Main Hero Card */}
              <div className="relative group">
                <div className="absolute inset-0 bg-gradient-to-r from-blue-600 to-indigo-700 rounded-[2.5rem] blur-2xl opacity-20 group-hover:opacity-30 transition-opacity"></div>
                <div className="relative bg-gradient-to-br from-blue-600 via-blue-700 to-indigo-800 rounded-[2.5rem] p-10 text-white overflow-hidden shadow-2xl border border-white/10">
                  <div className="relative z-10 flex flex-col md:flex-row items-center justify-between gap-8">
                    <div className="max-w-xl text-center md:text-left">
                      <motion.h2 
                        initial={{ opacity: 0, y: 15 }}
                        animate={{ opacity: 1, y: 0 }}
                        className="text-4xl md:text-5xl font-black mb-4 leading-[1.15] font-display tracking-tight"
                      >
                        🤖 TRỢ LÝ AI TẠO ĐỀ VÀ MA TRẬN
                      </motion.h2>
                      <motion.p 
                        initial={{ opacity: 0, y: 15 }}
                        animate={{ opacity: 1, y: 0 }}
                        transition={{ delay: 0.1 }}
                        className="text-blue-100 text-base md:text-lg opacity-90 font-medium leading-relaxed"
                      >
                        Hệ thống thông minh giúp bạn soạn đề kiểm tra, ma trận, đáp án và phân tích kết quả chỉ trong vài phút với độ chính xác cao.
                      </motion.p>
                    </div>
                    <div className="relative hidden lg:block">
                      <div className="absolute inset-0 bg-blue-400 blur-[100px] opacity-20 animate-pulse"></div>
                      <Brain className="w-56 h-56 text-white/15 relative z-10 animate-float" />
                    </div>
                  </div>
                  
                  {/* Decorative elements */}
                  <div className="absolute top-0 right-0 w-64 h-64 bg-white/5 rounded-full -mr-32 -mt-32 blur-3xl"></div>
                  <div className="absolute bottom-0 left-0 w-64 h-64 bg-blue-400/10 rounded-full -ml-32 -mb-32 blur-3xl"></div>
                </div>
              </div>

              {/* ② Các chức năng chính (6 cards) */}
              <div>
                <h3 className="text-[10px] font-black text-gray-400 uppercase tracking-widest font-display mb-3">Các chức năng chính</h3>
                <div className="grid grid-cols-6 gap-1.5 sm:gap-3">
                  {/* Card 1: Tạo đề */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => {
                      quickCreateRef.current?.scrollIntoView({ behavior: 'smooth' });
                    }}
                    className="bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all"
                  >
                    <div className="bg-blue-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform">
                      <FileText className="w-4 h-4 text-blue-600" />
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Tạo đề</span>
                  </motion.div>

                  {/* Card 2: Ma trận */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => {
                      setStructure('2');
                      setTimeout(() => {
                        quickCreateRef.current?.scrollIntoView({ behavior: 'smooth' });
                      }, 100);
                    }}
                    className="bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all"
                  >
                    <div className="bg-indigo-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform">
                      <PieChart className="w-4 h-4 text-indigo-600" />
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Ma trận</span>
                  </motion.div>

                  {/* Card 3: Quản trị */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => {
                      if (isAdmin || user?.email?.toLowerCase().trim() === 'viquynhnhu1990@gmail.com') {
                        setActiveTab('admin');
                      } else {
                        alert("Chức năng này chỉ dành cho Admin!");
                      }
                    }}
                    className={cn(
                      "bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all",
                      !(isAdmin || user?.email?.toLowerCase().trim() === 'viquynhnhu1990@gmail.com') && "opacity-60 cursor-not-allowed"
                    )}
                  >
                    <div className="bg-purple-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform relative">
                      <SettingsIcon className="w-4 h-4 text-purple-600" />
                      {pendingUsersCount > 0 && (
                        <span className="absolute -top-1 -right-1 w-3.5 h-3.5 bg-red-500 text-white text-[8px] flex items-center justify-center rounded-full font-bold">
                          {pendingUsersCount}
                        </span>
                      )}
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Quản trị</span>
                  </motion.div>

                  {/* Card 4: Phân tích */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => setActiveTab('analyze')}
                    className="bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all"
                  >
                    <div className="bg-amber-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform">
                      <BarChart3 className="w-4 h-4 text-amber-600" />
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Phân tích</span>
                  </motion.div>

                  {/* Card 5: Cấu hình tài khoản */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => setActiveTab('settings')}
                    className="bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all"
                  >
                    <div className="bg-slate-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform">
                      <User className="w-4 h-4 text-slate-600" />
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Cấu hình</span>
                  </motion.div>

                  {/* Card 6: Kho đề thi */}
                  <motion.div 
                    whileHover={{ y: -2, scale: 1.01 }}
                    onClick={() => setActiveTab('warehouse')}
                    className="bg-white rounded-xl p-2.5 border border-gray-100 shadow-sm cursor-pointer flex flex-col items-center text-center group transition-all"
                  >
                    <div className="bg-emerald-50 w-9 h-9 rounded-lg flex items-center justify-center mb-1.5 group-hover:scale-105 transition-transform">
                      <Database className="w-4 h-4 text-emerald-600" />
                    </div>
                    <span className="text-[10px] sm:text-xs font-bold text-gray-800 leading-none">Kho đề</span>
                  </motion.div>
                </div>
              </div>

              {/* ③ Khối "Tạo đề nhanh" */}
              <div ref={quickCreateRef} className="scroll-mt-6 bg-white rounded-3xl border border-gray-100 shadow-xl shadow-gray-200/40 overflow-hidden">
                <div className="bg-gradient-to-r from-blue-600 to-indigo-700 px-8 py-6 text-white flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    <div className="bg-white/20 p-2.5 rounded-xl backdrop-blur-sm shadow-inner">
                      <Sparkles className="w-6 h-6 text-white animate-pulse" />
                    </div>
                    <div>
                      <h3 className="text-xl font-black font-display tracking-tight">KHÔNG GIAN SOẠN ĐỀ & MA TRẬN THÔNG MINH</h3>
                      <p className="text-xs text-blue-100 font-medium opacity-80">Thiết lập thông tin nhanh và khởi chạy tạo đề thi, ma trận chuẩn GDPT 2018</p>
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="text-xs bg-white/20 px-3 py-1.5 rounded-lg font-bold border border-white/10">Phiên bản v2.0</span>
                  </div>
                </div>

                <div className="p-8 grid grid-cols-1 lg:grid-cols-2 gap-8">
                  {/* Cột trái: THÔNG TIN TẠO ĐỀ */}
                  <div className="space-y-6">
                    <h4 className="text-sm font-black text-gray-800 uppercase tracking-wider border-b pb-2 flex items-center gap-2">
                      <span className="w-2.5 h-2.5 bg-blue-600 rounded-full"></span>
                      THÔNG TIN TẠO ĐỀ
                    </h4>
                    
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      {/* Lớp */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Layers className="w-3.5 h-3.5" /> Chọn Lớp
                        </label>
                        <select 
                          value={grade}
                          onChange={(e) => {
                            const newGrade = e.target.value as Grade;
                            setGrade(newGrade);
                            if (newGrade === '1' || newGrade === '2') {
                              if (subject !== 'Toán' && subject !== 'Tiếng Anh') {
                                setSubject('Toán');
                              }
                            } else if (newGrade === '3') {
                              if (subject === 'Lịch sử & Địa lý' || subject === 'Khoa học') {
                                setSubject('Tin học');
                              }
                            }
                          }}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                        >
                          {['1', '2', '3', '4', '5'].map(l => (
                            <option key={l} value={l}>Lớp {l}</option>
                          ))}
                        </select>
                      </div>

                      {/* Môn học */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <BookOpen className="w-3.5 h-3.5" /> Chọn Môn học
                        </label>
                        <select 
                          value={subject}
                          onChange={(e) => setSubject(e.target.value)}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                        >
                          {subjects.map(s => (
                            <option key={s} value={s}>{s}</option>
                          ))}
                        </select>
                      </div>

                      {/* Bộ sách */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <BookOpen className="w-3.5 h-3.5" /> Bộ sách
                        </label>
                        <select 
                          value={bookSet}
                          onChange={(e) => setBookSet(e.target.value)}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                        >
                          <option>Kết nối tri thức</option>
                          <option>Cánh diều</option>
                          <option>Chân trời sáng tạo</option>
                        </select>
                      </div>

                      {/* Thời điểm */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Calendar className="w-3.5 h-3.5" /> Thời điểm
                        </label>
                        <select 
                          value={period}
                          onChange={(e) => setPeriod(e.target.value as any)}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                        >
                          <option value="Cuối kì I">Cuối học kì I</option>
                          <option value="Cuối năm">Cuối học kì II (Cuối năm)</option>
                        </select>
                      </div>

                      {/* Năm học */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Calendar className="w-3.5 h-3.5" /> Năm học
                        </label>
                        <input 
                          type="text"
                          value={schoolYear}
                          onChange={(e) => setSchoolYear(e.target.value)}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                          placeholder="2025 - 2026"
                        />
                      </div>

                      {/* Thời gian */}
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Clock className="w-3.5 h-3.5" /> Thời gian làm bài
                        </label>
                        <input 
                          type="text"
                          value={duration}
                          onChange={(e) => setDuration(e.target.value)}
                          className="w-full p-3.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-sm font-bold transition-all hover:bg-white"
                          placeholder="35 phút"
                        />
                      </div>
                    </div>

                    {/* Cấu trúc đề */}
                    <div className="space-y-3 pt-2">
                      <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                        <SettingsIcon className="w-3.5 h-3.5" /> Chế độ Tạo đề & Cấu trúc ma trận
                      </label>
                      <div className="flex flex-col gap-2.5">
                        {/* Option 1 */}
                        <button 
                          type="button"
                          onClick={() => setStructure('1')}
                          className={cn(
                            "flex items-start gap-3 p-3.5 rounded-2xl border text-left transition-all",
                            structure === '1' 
                              ? "bg-blue-50/70 border-blue-200 ring-2 ring-blue-500/10" 
                              : "bg-white border-gray-100 hover:border-gray-200"
                          )}
                        >
                          <div className={cn(
                            "w-5 h-5 rounded-full border-2 flex items-center justify-center shrink-0 mt-0.5",
                            structure === '1' ? "border-blue-600 bg-blue-600 text-white" : "border-gray-300 bg-white"
                          )}>
                            {structure === '1' && <div className="w-1.5 h-1.5 bg-white rounded-full" />}
                          </div>
                          <div>
                            <span className="text-sm font-black text-gray-800 block">⭐ Tạo theo ma trận mẫu chuẩn</span>
                            <span className="text-xs text-gray-500 font-medium">Sử dụng ma trận khung chính xác định sẵn chuẩn GDPT 2018 của Bộ GD&ĐT.</span>
                          </div>
                        </button>

                        {/* Option 2 */}
                        <button 
                          type="button"
                          onClick={() => setStructure('2')}
                          className={cn(
                            "flex items-start gap-3 p-3.5 rounded-2xl border text-left transition-all",
                            structure === '2' 
                              ? "bg-indigo-50/70 border-indigo-200 ring-2 ring-indigo-500/10" 
                              : "bg-white border-gray-100 hover:border-gray-200"
                          )}
                        >
                          <div className={cn(
                            "w-5 h-5 rounded-full border-2 flex items-center justify-center shrink-0 mt-0.5",
                            structure === '2' ? "border-indigo-600 bg-indigo-600 text-white" : "border-gray-300 bg-white"
                          )}>
                            {structure === '2' && <div className="w-1.5 h-1.5 bg-white rounded-full" />}
                          </div>
                          <div>
                            <span className="text-sm font-black text-gray-800 block">⭐⭐ Tự điều chỉnh ma trận cá nhân</span>
                            <span className="text-xs text-gray-500 font-medium">Cho phép tùy ý thay đổi tỉ lệ câu hỏi, số câu và điểm số cho từng phần.</span>
                          </div>
                        </button>

                        {/* Option 3 */}
                        <button 
                          type="button"
                          onClick={() => setStructure('3')}
                          className={cn(
                            "flex items-start gap-3 p-3.5 rounded-2xl border text-left transition-all",
                            structure === '3' 
                              ? "bg-purple-50/70 border-purple-200 ring-2 ring-purple-500/10" 
                              : "bg-white border-gray-100 hover:border-gray-200"
                          )}
                        >
                          <div className={cn(
                            "w-5 h-5 rounded-full border-2 flex items-center justify-center shrink-0 mt-0.5",
                            structure === '3' ? "border-purple-600 bg-purple-600 text-white" : "border-gray-300 bg-white"
                          )}>
                            {structure === '3' && <div className="w-1.5 h-1.5 bg-white rounded-full" />}
                          </div>
                          <div>
                            <span className="text-sm font-black text-gray-800 block">⭐⭐⭐ AI tự phân tích và đề xuất ma trận tối ưu</span>
                            <span className="text-xs text-gray-500 font-medium">Bạn tải file ma trận lên. AI tự động đọc, kiểm tra lỗi, đối chiếu GDPT 2018 và đề xuất tối ưu.</span>
                          </div>
                        </button>
                      </div>
                    </div>
                  </div>

                  {/* Cột phải: AI THAM KHẢO & UPLOAD FILE */}
                  <div className="space-y-6 flex flex-col justify-between">
                    <div className="space-y-6">
                      <h4 className="text-sm font-black text-gray-800 uppercase tracking-wider border-b pb-2 flex items-center gap-2">
                        <span className="w-2.5 h-2.5 bg-indigo-600 rounded-full"></span>
                        AI THAM KHẢO & TÀI LIỆU
                      </h4>

                      {/* Dropzone file upload */}
                      <div className="bg-gray-50/50 border-2 border-dashed border-gray-200 rounded-2xl p-6 text-center hover:bg-gray-50 hover:border-blue-400 transition-all relative group">
                        <input 
                          type="file" 
                          multiple 
                          onChange={(e) => handleFileSelection(e, 'source')} 
                          className="absolute inset-0 opacity-0 cursor-pointer z-10" 
                        />
                        <div className="flex flex-col items-center gap-2">
                          <div className="bg-blue-100 p-3.5 rounded-2xl text-blue-600 group-hover:scale-110 transition-all">
                            <Upload className="w-6 h-6" />
                          </div>
                          <span className="text-sm font-black text-gray-700">Tải tài liệu tham khảo hoặc ma trận</span>
                          <span className="text-xs text-gray-400 font-medium">Hỗ trợ Excel, Word, PDF, Ảnh chụp, Giáo án hoặc mục lục sách...</span>
                        </div>
                      </div>

                      {/* File Lists */}
                      {sourceFiles.length > 0 && (
                        <div className="space-y-2">
                          <span className="text-xs font-bold text-gray-500 uppercase tracking-wider block">Tài liệu đã tải lên ({sourceFiles.length})</span>
                          <div className="flex flex-wrap gap-2 max-h-[120px] overflow-y-auto p-1 bg-gray-50/30 rounded-xl">
                            {sourceFiles.map((f, i) => (
                              <div key={i} className="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-blue-100 text-[11px] font-bold shadow-sm">
                                <FileText className="w-3.5 h-3.5 text-blue-500" />
                                <span className="truncate max-w-[150px]">{f.name}</span>
                                <button 
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setSourceFiles(prev => prev.filter((_, idx) => idx !== i));
                                  }} 
                                  className="text-red-400 hover:text-red-600 transition-colors ml-1"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            ))}
                          </div>
                        </div>
                      )}

                      {/* AI Report / Matrix Analyzer Results (for Mode 3) */}
                      {structure === '3' && (
                        <div className="mt-4 border border-purple-100 bg-purple-50/20 rounded-2xl p-5 space-y-4 shadow-sm">
                          <div className="flex items-center justify-between">
                            <div className="flex items-center gap-2">
                              <Sparkles className="w-5 h-5 text-purple-600" />
                              <span className="text-sm font-black text-gray-800">Kết quả AI Phân tích Ma trận</span>
                            </div>
                            {sourceFiles.length > 0 && !matrixAnalysis && !analyzingMatrix && (
                              <button 
                                onClick={() => runMatrixAnalysis(sourceFiles)}
                                className="bg-purple-600 hover:bg-purple-700 text-white text-xs font-black px-4 py-2 rounded-xl shadow-md transition-all active:scale-95"
                              >
                                Bắt đầu phân tích
                              </button>
                            )}
                          </div>

                          {error && (
                            <div className="bg-red-50 border border-red-100 text-red-600 p-4 rounded-xl text-xs font-bold flex flex-col gap-2 shadow-inner">
                              <div className="flex items-center gap-2">
                                <AlertCircle className="w-4 h-4 text-red-500 shrink-0" />
                                <span>{error}</span>
                              </div>
                              <button
                                type="button"
                                onClick={() => {
                                  setError(null);
                                  setActiveTab('settings');
                                }}
                                className="w-fit bg-red-600 hover:bg-red-700 text-white text-[10px] font-black px-3 py-1.5 rounded-lg shadow-sm transition-all active:scale-95 self-start"
                              >
                                👤 CẤU HÌNH API KEY NGAY
                              </button>
                            </div>
                          )}

                          {analyzingMatrix && (
                            <div className="space-y-3 py-4 text-center">
                              <div className="w-8 h-8 border-4 border-purple-200 border-t-purple-600 rounded-full animate-spin mx-auto" />
                              <p className="text-xs font-bold text-purple-700 animate-pulse">
                                AI đang đọc dữ liệu, đối chiếu quy định và lập báo cáo nhanh...
                              </p>
                            </div>
                          )}

                          {!matrixAnalysis && !analyzingMatrix && (
                            <div className="text-center py-6 text-gray-500">
                              <AlertCircle className="w-8 h-8 mx-auto text-purple-400 mb-2 opacity-80" />
                              <p className="text-xs font-bold text-gray-600">Vui lòng tải lên file ma trận của bạn ở trên, sau đó nhấn "Bắt đầu phân tích".</p>
                            </div>
                          )}

                          {matrixAnalysis && !analyzingMatrix && (
                            <div className="space-y-4">
                              {/* Standard status indicators */}
                              <div className="grid grid-cols-1 md:grid-cols-3 gap-2 text-[11px] font-bold">
                                <div className="flex items-center gap-1.5 bg-white border border-gray-100 p-2 rounded-xl shadow-sm text-green-700">
                                  <Check className="w-3.5 h-3.5" /> Phân bố nội dung
                                </div>
                                <div className="flex items-center gap-1.5 bg-white border border-gray-100 p-2 rounded-xl shadow-sm text-green-700">
                                  <Check className="w-3.5 h-3.5" /> Mức độ nhận thức
                                </div>
                                <div className="flex items-center gap-1.5 bg-white border border-gray-100 p-2 rounded-xl shadow-sm text-green-700">
                                  <Check className="w-3.5 h-3.5" /> GDPT 2018
                                </div>
                              </div>

                              {/* Matrix valid statement */}
                              <div className={cn(
                                "p-3 rounded-xl border flex items-start gap-2 text-xs font-bold",
                                matrixAnalysis.isValid 
                                  ? "bg-green-50 border-green-200 text-green-800" 
                                  : "bg-amber-50 border-amber-200 text-amber-800"
                              )}>
                                {matrixAnalysis.isValid ? (
                                  <>
                                    <CheckCircle2 className="w-4 h-4 text-green-600 shrink-0 mt-0.5" />
                                    <div>
                                      <span>✔ Ma trận hợp lệ ({matrixAnalysis.totalQuestions} câu, {matrixAnalysis.totalPoints} điểm). Đúng quy định.</span>
                                    </div>
                                  </>
                                ) : (
                                  <>
                                    <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                                    <div>
                                      <span>⚠ Cảnh báo ma trận chưa đạt chuẩn ({matrixAnalysis.totalQuestions} câu, {matrixAnalysis.totalPoints} điểm).</span>
                                    </div>
                                  </>
                                )}
                              </div>

                              {/* Warnings list if any */}
                              {matrixAnalysis.warnings && matrixAnalysis.warnings.length > 0 && (
                                <div className="space-y-1">
                                  {matrixAnalysis.warnings.map((warn, wIdx) => (
                                    <div key={wIdx} className="flex items-start gap-1.5 text-xs text-amber-700 font-bold bg-amber-50/50 p-2 rounded-lg border border-amber-100">
                                      <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0 mt-0.5" />
                                      <span>{warn}</span>
                                    </div>
                                  ))}
                                </div>
                              )}

                              {/* Suggestions list */}
                              {matrixAnalysis.suggestions && matrixAnalysis.suggestions.length > 0 && (
                                <div className="bg-purple-50/60 p-4 rounded-xl border border-purple-100 space-y-2 text-xs">
                                  <span className="font-black text-purple-800 block uppercase tracking-wide">AI Đề xuất điều chỉnh:</span>
                                  <ul className="space-y-1.5 text-gray-700 font-bold list-disc list-inside">
                                    {matrixAnalysis.suggestions.map((sug, sIdx) => (
                                      <li key={sIdx}>{sug}</li>
                                    ))}
                                  </ul>
                                </div>
                              )}

                              {/* Suggested Matrix Table View */}
                              {suggestedMatrixEdit && (
                                <div className="bg-white border border-indigo-100 p-5 rounded-2xl space-y-4 shadow-sm">
                                  <div className="flex flex-wrap items-center justify-between border-b border-gray-100 pb-3 gap-2">
                                    <div className="flex items-center gap-2">
                                      <BarChart3 className="w-4 h-4 text-indigo-600 animate-bounce" />
                                      <span className="text-xs font-black text-indigo-900 uppercase tracking-wider">Hiệu chỉnh Ma trận đề xuất từ AI</span>
                                    </div>
                                    <div className="flex items-center gap-2">
                                      {(() => {
                                        const totPoints = Number((
                                          (suggestedMatrixEdit.mcCount * 0.5) +
                                          (suggestedMatrixEdit.tfCount * 1.0) +
                                          (suggestedMatrixEdit.matchCount * 1.0) +
                                          (suggestedMatrixEdit.fillCount * 1.0) +
                                          (suggestedMatrixEdit.essayNB * suggestedMatrixEdit.essayNBPoints) +
                                          (suggestedMatrixEdit.essayTH * suggestedMatrixEdit.essayTHPoints) +
                                          (suggestedMatrixEdit.essayVD * suggestedMatrixEdit.essayVDPoints) +
                                          (suggestedMatrixEdit.practiceCount * suggestedMatrixEdit.practicePoints)
                                        ).toFixed(2));
                                        
                                        return totPoints === 10
                                          ? <span className="bg-emerald-50 text-emerald-700 text-[10px] font-black px-2 py-1 rounded-lg border border-emerald-100 flex items-center gap-1">✓ Đạt chuẩn 10.0 điểm</span>
                                          : <span className="bg-amber-50 text-amber-700 text-[10px] font-black px-2 py-1 rounded-lg border border-amber-100 flex items-center gap-1">⚠ Tổng: {totPoints}đ (Nên bằng 10)</span>;
                                      })()}
                                    </div>
                                  </div>

                                  {/* Grid types */}
                                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-[11px]">
                                    <div className="bg-gray-50/50 p-2.5 rounded-xl border border-gray-100 space-y-1">
                                      <span className="text-gray-500 font-bold block">Trắc nghiệm</span>
                                      <div className="flex items-center gap-1.5">
                                        <input 
                                          type="number"
                                          value={suggestedMatrixEdit.mcCount}
                                          onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, mcCount: Number(e.target.value) })}
                                          className="w-full p-1 bg-white rounded border border-gray-200 text-center font-black text-xs text-gray-800 focus:ring-1 focus:ring-indigo-500"
                                        />
                                        <span className="text-[10px] text-gray-400 font-medium shrink-0">câu</span>
                                      </div>
                                    </div>
                                    <div className="bg-gray-50/50 p-2.5 rounded-xl border border-gray-100 space-y-1">
                                      <span className="text-gray-500 font-bold block">Đúng / Sai</span>
                                      <div className="flex items-center gap-1.5">
                                        <input 
                                          type="number"
                                          value={suggestedMatrixEdit.tfCount}
                                          onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, tfCount: Number(e.target.value) })}
                                          className="w-full p-1 bg-white rounded border border-gray-200 text-center font-black text-xs text-gray-800 focus:ring-1 focus:ring-indigo-500"
                                        />
                                        <span className="text-[10px] text-gray-400 font-medium shrink-0">câu</span>
                                      </div>
                                    </div>
                                    <div className="bg-gray-50/50 p-2.5 rounded-xl border border-gray-100 space-y-1">
                                      <span className="text-gray-500 font-bold block">Nối cột</span>
                                      <div className="flex items-center gap-1.5">
                                        <input 
                                          type="number"
                                          value={suggestedMatrixEdit.matchCount}
                                          onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, matchCount: Number(e.target.value) })}
                                          className="w-full p-1 bg-white rounded border border-gray-200 text-center font-black text-xs text-gray-800 focus:ring-1 focus:ring-indigo-500"
                                        />
                                        <span className="text-[10px] text-gray-400 font-medium shrink-0">câu</span>
                                      </div>
                                    </div>
                                    <div className="bg-gray-50/50 p-2.5 rounded-xl border border-gray-100 space-y-1">
                                      <span className="text-gray-500 font-bold block">Điền khuyết</span>
                                      <div className="flex items-center gap-1.5">
                                        <input 
                                          type="number"
                                          value={suggestedMatrixEdit.fillCount}
                                          onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, fillCount: Number(e.target.value) })}
                                          className="w-full p-1 bg-white rounded border border-gray-200 text-center font-black text-xs text-gray-800 focus:ring-1 focus:ring-indigo-500"
                                        />
                                        <span className="text-[10px] text-gray-400 font-medium shrink-0">câu</span>
                                      </div>
                                    </div>
                                  </div>

                                  {/* Essay & Practice */}
                                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-[11px] pt-1">
                                    <div className="bg-gray-50/50 p-3 rounded-xl border border-gray-100 space-y-2">
                                      <span className="text-gray-500 font-black block">Tự luận</span>
                                      <div className="grid grid-cols-3 gap-1.5 text-[10px]">
                                        <div className="space-y-1">
                                          <span className="text-gray-400 block font-bold text-center">Nhận biết</span>
                                          <div className="flex gap-1 items-center">
                                            <input 
                                              type="number"
                                              value={suggestedMatrixEdit.essayNB}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayNB: Number(e.target.value) })}
                                              className="w-full p-1 bg-white rounded border border-gray-200 text-center font-bold"
                                            />
                                            <input 
                                              type="number"
                                              step="0.5"
                                              value={suggestedMatrixEdit.essayNBPoints}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayNBPoints: Number(e.target.value) })}
                                              className="w-full p-1 bg-blue-50 text-blue-700 rounded border border-blue-100 text-center font-black"
                                              title="Điểm"
                                            />
                                          </div>
                                        </div>
                                        <div className="space-y-1">
                                          <span className="text-gray-400 block font-bold text-center">Thông hiểu</span>
                                          <div className="flex gap-1 items-center">
                                            <input 
                                              type="number"
                                              value={suggestedMatrixEdit.essayTH}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayTH: Number(e.target.value) })}
                                              className="w-full p-1 bg-white rounded border border-gray-200 text-center font-bold"
                                            />
                                            <input 
                                              type="number"
                                              step="0.5"
                                              value={suggestedMatrixEdit.essayTHPoints}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayTHPoints: Number(e.target.value) })}
                                              className="w-full p-1 bg-indigo-50 text-indigo-700 rounded border border-indigo-100 text-center font-black"
                                              title="Điểm"
                                            />
                                          </div>
                                        </div>
                                        <div className="space-y-1">
                                          <span className="text-gray-400 block font-bold text-center">Vận dụng</span>
                                          <div className="flex gap-1 items-center">
                                            <input 
                                              type="number"
                                              value={suggestedMatrixEdit.essayVD}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayVD: Number(e.target.value) })}
                                              className="w-full p-1 bg-white rounded border border-gray-200 text-center font-bold"
                                            />
                                            <input 
                                              type="number"
                                              step="0.5"
                                              value={suggestedMatrixEdit.essayVDPoints}
                                              onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, essayVDPoints: Number(e.target.value) })}
                                              className="w-full p-1 bg-purple-50 text-purple-700 rounded border border-purple-100 text-center font-black"
                                              title="Điểm"
                                            />
                                          </div>
                                        </div>
                                      </div>
                                    </div>
                                    <div className="bg-gray-50/50 p-3 rounded-xl border border-gray-100 space-y-2">
                                      <span className="text-gray-500 font-black block">Thực hành máy tính</span>
                                      <div className="grid grid-cols-2 gap-2 text-[10px]">
                                        <div className="space-y-1">
                                          <span className="text-gray-400 block font-bold text-center">Số câu</span>
                                          <input 
                                            type="number"
                                            value={suggestedMatrixEdit.practiceCount}
                                            onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, practiceCount: Number(e.target.value) })}
                                            className="w-full p-1 bg-white rounded border border-gray-200 text-center font-bold text-xs"
                                          />
                                        </div>
                                        <div className="space-y-1">
                                          <span className="text-gray-400 block font-bold text-center">Điểm/Câu</span>
                                          <input 
                                            type="number"
                                            step="0.5"
                                            value={suggestedMatrixEdit.practicePoints}
                                            onChange={(e) => setSuggestedMatrixEdit({ ...suggestedMatrixEdit, practicePoints: Number(e.target.value) })}
                                            className="w-full p-1 bg-indigo-50 text-indigo-700 rounded border border-indigo-100 text-center font-black text-xs"
                                          />
                                        </div>
                                      </div>
                                    </div>
                                  </div>

                                  {/* Action buttons side-by-side */}
                                  <div className="flex flex-col sm:flex-row gap-2 pt-2">
                                    <button
                                      type="button"
                                      onClick={downloadSuggestedMatrixWord}
                                      className="flex-1 bg-white hover:bg-gray-50 text-gray-700 border border-gray-200 font-bold py-3.5 px-4 rounded-xl shadow-sm flex items-center justify-center gap-2 transition-all active:scale-[0.98] text-xs uppercase"
                                    >
                                      <FileText className="w-4 h-4 text-blue-600 shrink-0" />
                                      Tải bản Word Ma trận (.docx)
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setMatrix({
                                          ...matrix,
                                          mcCount: suggestedMatrixEdit.mcCount,
                                          tfCount: suggestedMatrixEdit.tfCount,
                                          matchCount: suggestedMatrixEdit.matchCount,
                                          fillCount: suggestedMatrixEdit.fillCount,
                                          essayNB: suggestedMatrixEdit.essayNB,
                                          essayNBPoints: suggestedMatrixEdit.essayNBPoints,
                                          essayTH: suggestedMatrixEdit.essayTH,
                                          essayTHPoints: suggestedMatrixEdit.essayTHPoints,
                                          essayVD: suggestedMatrixEdit.essayVD,
                                          essayVDPoints: suggestedMatrixEdit.essayVDPoints,
                                          practiceCount: suggestedMatrixEdit.practiceCount,
                                          practicePoints: suggestedMatrixEdit.practicePoints,
                                        });
                                        setStructure('2');
                                        setTimeout(() => {
                                          quickCreateRef.current?.scrollIntoView({ behavior: 'smooth' });
                                        }, 150);
                                      }}
                                      className="flex-[1.2] bg-indigo-600 hover:bg-indigo-700 text-white font-extrabold py-2 px-3 rounded-lg shadow-md shadow-indigo-100 flex items-center justify-center gap-1.5 transition-all active:scale-[0.98] text-xs uppercase"
                                    >
                                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-400 animate-pulse shrink-0" />
                                      Áp dụng & Chỉnh sửa chi tiết
                                    </button>
                                  </div>
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      )}
                    </div>

                    {/* Bottom CTA to start generating */}
                    <div className="pt-4 border-t border-gray-100 space-y-4">
                      {error && (
                        <div className="bg-red-50 border border-red-100 text-red-600 p-4 rounded-xl text-xs font-bold flex flex-col gap-2 shadow-inner">
                          <div className="flex items-center gap-2">
                            <AlertCircle className="w-4 h-4 text-red-500 shrink-0" />
                            <span>{error}</span>
                          </div>
                          <button
                            type="button"
                            onClick={() => {
                              setError(null);
                              setActiveTab('settings');
                            }}
                            className="w-fit bg-red-600 hover:bg-red-700 text-white text-[10px] font-black px-3 py-1.5 rounded-lg shadow-sm transition-all active:scale-95 self-start"
                          >
                            👤 ĐI TỚI CẤU HÌNH API KEY
                          </button>
                        </div>
                      )}
                      <button 
                        onClick={() => generateAIExam()}
                        disabled={loading}
                        className={cn(
                          "w-full md:w-auto px-16 py-4.5 rounded-2xl md:rounded-[2rem] font-black text-base md:text-lg shadow-2xl transition-all flex items-center justify-center gap-3 uppercase tracking-widest font-display mx-auto",
                          loading ? "bg-gray-400 cursor-not-allowed text-white" : "bg-gradient-to-r from-blue-600 via-indigo-600 to-purple-600 text-white hover:shadow-blue-500/40 hover:-translate-y-1 active:scale-95"
                        )}
                      >
                        {loading ? (
                          <>
                            <div className="w-5 h-5 border-3 border-white/30 border-t-white rounded-full animate-spin" />
                            Đang tạo đề thi AI...
                          </>
                        ) : (
                          <>
                            <Sparkles className="w-5 h-5 animate-pulse text-amber-300" /> Bắt đầu tạo đề ngay
                          </>
                        )}
                      </button>
                    </div>
                  </div>
                </div>

                {/* HƯỚNG DẪN CÁCH TẠO ĐỀ */}
                <div className="px-8 pb-8 pt-4 border-t border-gray-100">
                  <ExamCreationGuide />
                </div>

                {/* Chế độ 2: Ma trận cá nhân (Tự điều chỉnh) rendered in Dashboard */}
                {structure === '2' && (
                  <div className="border-t border-gray-100 p-8 bg-gray-50/30 space-y-6">
                    <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4">
                      <div>
                        <h4 className="text-base font-black text-gray-800 uppercase tracking-wider flex items-center gap-2">
                          <span className="w-2.5 h-2.5 bg-indigo-600 rounded-full animate-pulse"></span>
                          THIẾT LẬP MA TRẬN CÁ NHÂN CHI TIẾT
                        </h4>
                        <p className="text-xs text-gray-500 font-bold mt-1">Điều chỉnh cấu trúc câu hỏi và phân bổ điểm số của đề thi.</p>
                      </div>
                      <div className="flex items-center gap-2 bg-gradient-to-r from-blue-600 to-indigo-700 text-white px-5 py-2.5 rounded-2xl shadow-lg shadow-blue-200 shrink-0">
                        <BarChart3 className="w-4 h-4" />
                        <span className="text-sm font-black font-display tracking-tight">Tổng điểm: {totalPoints.toFixed(1)} / 10</span>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6 pt-4 border-t border-gray-200">
                      <div>
                        <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-widest font-display mb-3 flex items-center gap-2">
                          <span className="w-1.5 h-1.5 bg-blue-500 rounded-full"></span>
                          Trắc nghiệm (Có thể chỉnh điểm từng câu)
                        </h4>
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                          <MatrixInput 
                            label="Nhiều lựa chọn" 
                            count={matrix.mcCount} 
                            points={matrix.mcPoints} 
                            onCountChange={(v) => setMatrix({...matrix, mcCount: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, mcPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixInput 
                            label="Đúng / Sai" 
                            count={matrix.tfCount} 
                            points={matrix.tfPoints} 
                            onCountChange={(v) => setMatrix({...matrix, tfCount: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, tfPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixInput 
                            label="Nối cột" 
                            count={matrix.matchCount} 
                            points={matrix.matchPoints} 
                            onCountChange={(v) => setMatrix({...matrix, matchCount: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, matchPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixInput 
                            label="Điền khuyết" 
                            count={matrix.fillCount} 
                            points={matrix.fillPoints} 
                            onCountChange={(v) => setMatrix({...matrix, fillCount: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, fillPoints: v})} 
                            disabled={false} 
                          />
                        </div>
                      </div>

                      <div>
                        <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-widest font-display mb-3 flex items-center gap-2">
                          <span className="w-1.5 h-1.5 bg-indigo-500 rounded-full"></span>
                          Tự luận & Thực hành (Tùy chỉnh điểm)
                        </h4>
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                          <MatrixGroupInput 
                            label="Tự luận Nhận biết" 
                            count={matrix.essayNB} 
                            points={matrix.essayNBPoints} 
                            onCountChange={(v) => setMatrix({...matrix, essayNB: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, essayNBPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixGroupInput 
                            label="Tự luận Thông hiểu" 
                            count={matrix.essayTH} 
                            points={matrix.essayTHPoints} 
                            onCountChange={(v) => setMatrix({...matrix, essayTH: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, essayTHPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixGroupInput 
                            label="Tự luận Vận dụng" 
                            count={matrix.essayVD} 
                            points={matrix.essayVDPoints} 
                            onCountChange={(v) => setMatrix({...matrix, essayVD: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, essayVDPoints: v})} 
                            disabled={false} 
                          />
                          <MatrixGroupInput 
                            label="Thực hành máy" 
                            count={matrix.practiceCount} 
                            points={matrix.practicePoints} 
                            onCountChange={(v) => setMatrix({...matrix, practiceCount: v})} 
                            onPointsChange={(v) => setMatrix({...matrix, practicePoints: v})} 
                            disabled={false} 
                          />
                        </div>
                      </div>
                    </div>
                  </div>
                )}
              </div>
            </motion.div>
          )}

          {activeTab === 'generate' && (
            <motion.div 
              key="generate"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="max-w-5xl mx-auto space-y-8"
            >
              <div className="bg-white rounded-[2rem] shadow-sm border border-gray-100 overflow-hidden">
                <div className="bg-gradient-to-r from-blue-600 to-indigo-700 p-8 text-white flex items-center justify-between shadow-lg">
                  <div className="flex items-center gap-4">
                    <div className="bg-white/20 p-3 rounded-2xl backdrop-blur-md shadow-inner">
                      <SettingsIcon className="w-8 h-8" />
                    </div>
                    <div>
                      <h2 className="text-2xl font-black font-display tracking-tight">Cấu hình đề thi</h2>
                      <p className="text-blue-100 text-xs font-medium opacity-80">Thiết lập các thông số cơ bản cho đề kiểm tra của bạn</p>
                    </div>
                  </div>
                  <button 
                    onClick={() => setActiveTab('dashboard')} 
                    className="bg-white/10 hover:bg-white/20 px-3.5 py-1.5 rounded-lg text-xs font-semibold backdrop-blur-sm transition-all border border-white/10"
                  >
                    Quay lại Dashboard
                  </button>
                </div>

                <div className="p-8 space-y-10">
                  {/* Section 1: Thông tin chung */}
                  <section>
                    <h3 className="text-sm font-black text-gray-400 uppercase tracking-widest mb-6 flex items-center gap-2 font-display">
                      <span className="w-12 h-[2px] bg-blue-600 rounded-full"></span>
                      Thông tin chung
                    </h3>
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Layers className="w-3.5 h-3.5" /> Môn học
                        </label>
                        <select 
                          value={subject}
                          onChange={(e) => setSubject(e.target.value)}
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        >
                          {subjects.map(s => <option key={s} value={s}>{s}</option>)}
                        </select>
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <BookOpen className="w-3.5 h-3.5" /> Bộ sách
                        </label>
                        <select 
                          value={bookSet}
                          onChange={(e) => setBookSet(e.target.value)}
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        >
                          <option>Kết nối tri thức</option>
                          <option>Cánh diều</option>
                          <option>Chân trời sáng tạo</option>
                        </select>
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Layers className="w-3.5 h-3.5" /> Lớp
                        </label>
                        <div className="flex gap-2">
                          {['1', '2', '3', '4', '5'].map(l => (
                            <button 
                              key={l}
                              onClick={() => {
                                const newGrade = l as Grade;
                                setGrade(newGrade);
                                if (newGrade === '1' || newGrade === '2') {
                                  if (subject !== 'Toán' && subject !== 'Tiếng Anh') {
                                    setSubject('Toán');
                                  }
                                } else if (newGrade === '3') {
                                  if (subject === 'Lịch sử & Địa lý' || subject === 'Khoa học') {
                                    setSubject('Tin học');
                                  }
                                }
                              }}
                              className={cn(
                                "flex-1 py-2 rounded-xl font-bold transition-all text-xs shadow-sm hover:scale-[1.01]",
                                grade === l ? "bg-blue-600 text-white shadow-blue-100" : "bg-gray-100 text-gray-500 hover:bg-gray-200"
                              )}
                            >
                              Lớp {l}
                            </button>
                          ))}
                        </div>
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Calendar className="w-3.5 h-3.5" /> Thời điểm
                        </label>
                        <div className="flex gap-2">
                          {['Cuối kì I', 'Cuối năm'].map(p => (
                            <button 
                              key={p}
                              onClick={() => {
                                setPeriod(p as Period);
                                setExamTitle(`ĐỀ KIỂM TRA ĐỊNH KỲ ${p.toUpperCase()}`);
                              }}
                              className={cn(
                                "flex-1 py-2 rounded-xl font-bold transition-all text-xs shadow-sm hover:scale-[1.01]",
                                period === p ? "bg-blue-600 text-white shadow-blue-100" : "bg-gray-100 text-gray-500 hover:bg-gray-200"
                              )}
                            >
                              {p}
                            </button>
                          ))}
                        </div>
                      </div>

                      <div className="space-y-2 md:col-span-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <FileText className="w-3.5 h-3.5" /> Tên đề kiểm tra
                        </label>
                        <input 
                          type="text"
                          value={examTitle}
                          onChange={(e) => setExamTitle(e.target.value)}
                          placeholder="Ví dụ: ĐỀ KIỂM TRA ĐỊNH KỲ CUỐI KÌ I"
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        />
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Calendar className="w-3.5 h-3.5" /> Năm học
                        </label>
                        <input 
                          type="text"
                          value={schoolYear}
                          onChange={(e) => setSchoolYear(e.target.value)}
                          placeholder="Ví dụ: 2025 - 2026"
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        />
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <Clock className="w-3.5 h-3.5" /> Thời gian làm bài
                        </label>
                        <input 
                          type="text"
                          value={duration}
                          onChange={(e) => setDuration(e.target.value)}
                          placeholder="Ví dụ: 35 phút"
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        />
                      </div>

                      <div className="space-y-2">
                        <label className="text-xs font-bold text-gray-500 flex items-center gap-2">
                          <SettingsIcon className="w-3.5 h-3.5" /> Cấu trúc đề
                        </label>
                        <select 
                          value={structure}
                          onChange={(e) => setStructure(e.target.value as Structure)}
                          className="w-full p-2.5 rounded-xl border border-gray-100 outline-none focus:ring-2 focus:ring-blue-500 bg-gray-50/50 text-xs font-semibold transition-all hover:bg-white hover:border-blue-200"
                        >
                          <option value="1">Cấu trúc 1 (Mặc định)</option>
                          <option value="2">Cấu trúc 2 (Tùy chỉnh ma trận)</option>
                        </select>
                      </div>
                    </div>
                  </section>

                  {/* Section 2: Tài liệu & Nội dung */}
                  <section className="space-y-8">
                    <div className="flex items-center justify-between">
                      <h3 className="text-sm font-black text-gray-400 uppercase tracking-widest flex items-center gap-2 font-display">
                        <span className="w-12 h-[2px] bg-blue-600 rounded-full"></span>
                        Tài liệu & Nội dung
                      </h3>
                    </div>
                    
                    <div className="grid grid-cols-1 gap-6">
                      {/* TẢI TÀI LIỆU NGUÔN */}
                      <div className="bg-gray-50/50 rounded-2xl p-6 border border-gray-100">
                        <div className="flex items-center justify-between mb-4">
                          <label className="text-sm font-bold text-gray-700 flex items-center gap-3 font-display">
                            <div className="bg-blue-600 text-white w-6 h-6 rounded-full flex items-center justify-center text-[10px] shrink-0 shadow-md">1</div>
                            <div className="flex flex-col">
                              <span className="uppercase tracking-tight">TẢI TÀI LIỆU NGUÔN (kế hoạch môn học, công văn 2345, thông tư 27, ...)</span>
                            </div>
                          </label>
                          <div className="flex items-center gap-2">
                            <div className="relative">
                              <input type="file" multiple onChange={(e) => handleFileSelection(e, 'source')} className="absolute inset-0 opacity-0 cursor-pointer" />
                              <div className="flex items-center gap-1.5 px-3 py-1.5 bg-white border border-gray-200 rounded-lg text-xs font-bold hover:bg-blue-50 hover:border-blue-200 transition-all shadow-sm group">
                                <Upload className="w-3.5 h-3.5 text-blue-600 group-hover:scale-110 transition-transform" /> Tải file
                              </div>
                            </div>
                          </div>
                        </div>
                        {sourceFiles.length > 0 && (
                          <div className="flex flex-wrap gap-2 mt-2">
                            {sourceFiles.map((f, i) => (
                              <div key={i} className="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-blue-100 text-[10px] font-medium shadow-sm">
                                <FileText className="w-3 h-3 text-blue-500" />
                                <span className="truncate max-w-[150px]">{f.name}</span>
                                <button onClick={() => setSourceFiles(prev => prev.filter((_, idx) => idx !== i))} className="text-red-400 hover:text-red-600">
                                  <Trash2 className="w-3 h-3" />
                                </button>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>

                      {/* TẢI DANH MỤC CHỦ ĐỀ VÀ BÀI HỌC SÁCH GIÁO KHOA (PDF) */}
                      <div className="bg-gray-50/50 rounded-2xl p-6 border border-gray-100">
                        <div className="flex items-center justify-between mb-4">
                          <label className="text-sm font-bold text-gray-700 flex items-center gap-3 font-display">
                            <div className="bg-blue-600 text-white w-6 h-6 rounded-full flex items-center justify-center text-[10px] shrink-0 shadow-md">2</div>
                            <span className="uppercase tracking-tight">TẢI DANH MỤC CHỦ ĐỀ VÀ BÀI HỌC SÁCH GIÁO KHOA (PDF)</span>
                          </label>
                          <div className="flex items-center gap-2">
                            <div className="relative">
                              <input type="file" multiple onChange={(e) => handleFileSelection(e, 'sgk')} className="absolute inset-0 opacity-0 cursor-pointer" />
                              <div className="flex items-center gap-1.5 px-3 py-1.5 bg-white border border-gray-200 rounded-lg text-xs font-bold hover:bg-blue-50 hover:border-blue-200 transition-all shadow-sm group">
                                <Upload className="w-3.5 h-3.5 text-blue-600 group-hover:scale-110 transition-transform" /> Tải file
                              </div>
                            </div>
                          </div>
                        </div>
                        <textarea 
                          value={sgkCatalog}
                          onChange={(e) => setSgkCatalog(e.target.value)}
                          placeholder="Dán mục lục sách giáo khoa hoặc nội dung bài học vào đây để AI gán đúng chủ đề cho ma trận..."
                          className="w-full p-4 rounded-xl border border-gray-200 outline-none focus:ring-2 focus:ring-blue-500 min-h-[100px] text-sm bg-white"
                        />
                        {sgkFiles.length > 0 && (
                          <div className="flex flex-wrap gap-2 mt-3">
                            {sgkFiles.map((f, i) => (
                              <div key={i} className="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-blue-100 text-[10px] font-medium shadow-sm">
                                <FileText className="w-3 h-3 text-blue-500" />
                                <span className="truncate max-w-[150px]">{f.name}</span>
                                <button onClick={() => setSgkFiles(prev => prev.filter((_, idx) => idx !== i))} className="text-red-400 hover:text-red-600">
                                  <Trash2 className="w-3 h-3" />
                                </button>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                    </div>
                  </section>

                  {/* Section 3: Ma trận đề thi */}
                  <section>
                    <div className="flex items-center justify-between mb-6">
                      <h3 className="text-sm font-black text-gray-400 uppercase tracking-widest flex items-center gap-2 font-display">
                        <span className="w-12 h-[2px] bg-blue-600 rounded-full"></span>
                        Ma trận đề thi
                      </h3>
                      <button 
                        onClick={importMatrixFromSheets}
                        className="flex items-center gap-2 text-emerald-700 text-[10px] font-black uppercase tracking-widest hover:bg-emerald-100 transition-all bg-emerald-50 px-4 py-2 rounded-xl border border-emerald-200 shadow-sm font-display"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5" /> Nhập từ Sheets
                      </button>
                    </div>

                    <div className="bg-gray-50 rounded-2xl p-6 border border-gray-100">
                      <div className="flex items-center justify-between mb-6">
                        <button 
                          onClick={() => setShowMatrix(!showMatrix)}
                          className="flex items-center gap-2 text-blue-600 font-bold text-sm hover:text-blue-700 transition-colors"
                        >
                          {showMatrix ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />} 
                          {structure === '1' ? 'Xem ma trận mặc định' : 'Tùy chỉnh ma trận chi tiết'}
                        </button>
                        <div className="flex items-center gap-2 bg-gradient-to-r from-blue-600 to-indigo-700 text-white px-5 py-2.5 rounded-2xl shadow-lg shadow-blue-200">
                          <BarChart3 className="w-4 h-4" />
                          <span className="text-sm font-black font-display tracking-tight">Tổng điểm: {(
                            matrix.mcCount * (matrix.mcPoints ?? 0.5) + 
                            matrix.tfCount * (matrix.tfPoints ?? 1) + 
                            matrix.matchCount * (matrix.matchPoints ?? 1) + 
                            matrix.fillCount * (matrix.fillPoints ?? 1) + 
                            matrix.essayNB * matrix.essayNBPoints + 
                            matrix.essayTH * matrix.essayTHPoints + 
                            matrix.essayVD * matrix.essayVDPoints + 
                            matrix.practiceCount * matrix.practicePoints
                          ).toFixed(1)} / 10</span>
                        </div>
                      </div>

                      <AnimatePresence>
                        {showMatrix && (
                          <motion.div 
                            initial={{ height: 0, opacity: 0 }}
                            animate={{ height: 'auto', opacity: 1 }}
                            exit={{ height: 0, opacity: 0 }}
                            className="overflow-hidden"
                          >
                            <div className="grid grid-cols-1 md:grid-cols-3 gap-8 pt-4 border-t border-gray-200">
                              <div className="space-y-4">
                                <h4 className="text-[10px] font-black text-gray-400 uppercase tracking-widest font-display">Tỉ lệ mức độ</h4>
                                <div className="space-y-4">
                                  <div className="flex items-center justify-between bg-white p-4 rounded-2xl border border-gray-100 shadow-sm">
                                    <span className="text-xs font-bold text-gray-600">Trắc nghiệm (%)</span>
                                    <input 
                                      type="number" 
                                      value={matrix.tnRatio}
                                      onChange={(e) => setMatrix({...matrix, tnRatio: Number(e.target.value)})}
                                      className="w-20 p-2 rounded-xl border border-gray-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-blue-500 bg-gray-50/50"
                                      disabled={structure === '1'}
                                    />
                                  </div>
                                  <div className="flex items-center justify-between bg-white p-4 rounded-2xl border border-gray-100 shadow-sm">
                                    <span className="text-xs font-bold text-gray-600">Vận dụng (%)</span>
                                    <input 
                                      type="number" 
                                      value={matrix.vdRatio}
                                      onChange={(e) => setMatrix({...matrix, vdRatio: Number(e.target.value)})}
                                      className="w-20 p-2 rounded-xl border border-gray-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-blue-500 bg-gray-50/50"
                                      disabled={structure === '1'}
                                    />
                                  </div>
                                </div>
                              </div>

                              <div className="space-y-6 md:col-span-2">
                                <div>
                                  <h4 className="text-[10px] font-black text-gray-400 uppercase tracking-widest font-display mb-3 flex items-center gap-2">
                                    <span className="w-1.5 h-1.5 bg-blue-500 rounded-full"></span>
                                    Trắc nghiệm (Có thể chỉnh điểm từng câu)
                                  </h4>
                                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                                    <MatrixInput 
                                      label="Nhiều lựa chọn" 
                                      count={matrix.mcCount} 
                                      points={matrix.mcPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, mcCount: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, mcPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixInput 
                                      label="Đúng / Sai" 
                                      count={matrix.tfCount} 
                                      points={matrix.tfPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, tfCount: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, tfPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixInput 
                                      label="Nối cột" 
                                      count={matrix.matchCount} 
                                      points={matrix.matchPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, matchCount: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, matchPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixInput 
                                      label="Điền khuyết" 
                                      count={matrix.fillCount} 
                                      points={matrix.fillPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, fillCount: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, fillPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                  </div>
                                </div>

                                <div>
                                  <h4 className="text-[10px] font-black text-gray-400 uppercase tracking-widest font-display mb-3 flex items-center gap-2">
                                    <span className="w-1.5 h-1.5 bg-indigo-500 rounded-full"></span>
                                    Tự luận & Thực hành (Tùy chỉnh điểm)
                                  </h4>
                                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                                    <MatrixGroupInput 
                                      label="Tự luận Nhận biết" 
                                      count={matrix.essayNB} 
                                      points={matrix.essayNBPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, essayNB: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, essayNBPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixGroupInput 
                                      label="Tự luận Thông hiểu" 
                                      count={matrix.essayTH} 
                                      points={matrix.essayTHPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, essayTH: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, essayTHPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixGroupInput 
                                      label="Tự luận Vận dụng" 
                                      count={matrix.essayVD} 
                                      points={matrix.essayVDPoints} 
                                      onCountChange={(v) => setMatrix({...matrix, essayVD: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, essayVDPoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                    <MatrixGroupInput 
                                      label="Thực hành máy" 
                                      count={matrix.practiceCount} 
                                      points={matrix.practicePoints} 
                                      onCountChange={(v) => setMatrix({...matrix, practiceCount: v})} 
                                      onPointsChange={(v) => setMatrix({...matrix, practicePoints: v})} 
                                      disabled={structure === '1'} 
                                    />
                                  </div>
                                </div>
                              </div>
                            </div>
                          </motion.div>
                        )}
                      </AnimatePresence>
                    </div>
                  </section>
                </div>

                <div className="bg-gray-50 p-6 border-t border-gray-100 flex flex-col items-center gap-4">
                  <button 
                    onClick={() => generateAIExam()}
                    disabled={loading}
                    className={cn(
                      "w-full md:w-auto px-16 py-4.5 rounded-2xl md:rounded-[2rem] font-black text-base md:text-lg shadow-2xl transition-all flex items-center justify-center gap-3 uppercase tracking-widest font-display mx-auto",
                      loading ? "bg-gray-400 cursor-not-allowed text-white" : "bg-gradient-to-r from-blue-600 via-indigo-600 to-purple-600 text-white hover:shadow-blue-500/40 hover:-translate-y-1 active:scale-95"
                    )}
                  >
                    {loading ? (
                      <>
                        <div className="w-5 h-5 border-3 border-white/30 border-t-white rounded-full animate-spin" />
                        Đang tạo đề...
                      </>
                    ) : (
                      <>
                        <Brain className="w-5 h-5 animate-pulse text-purple-200" /> BẮT ĐẦU TẠO ĐỀ
                      </>
                    )}
                  </button>

                  {error && (
                    <div className="flex items-center gap-2 text-red-600 text-xs font-bold bg-red-50 px-4 py-2 rounded-xl border border-red-100">
                      <AlertCircle className="w-4 h-4" /> {error}
                    </div>
                  )}

                  {/* HƯỚNG DẪN CÁCH TẠO ĐỀ */}
                  <ExamCreationGuide />
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'analyze' && (
            <motion.div 
              key="analyze"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              className="bg-white rounded-3xl shadow-xl p-8 max-w-5xl mx-auto"
            >
              <div className="flex items-center justify-between mb-8">
                <h2 className="text-2xl font-bold text-blue-900 flex items-center gap-2">
                  <BarChart3 className="w-6 h-6" /> Thống kê & Đánh giá kết quả
                </h2>
                <button onClick={() => setActiveTab('dashboard')} className="text-gray-400 hover:text-gray-600">
                  Quay lại
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-4 gap-6 mb-8">
                <div className="bg-emerald-50 p-6 rounded-2xl border border-emerald-100">
                  <p className="text-emerald-600 text-sm font-bold uppercase mb-1">Tỷ lệ đạt</p>
                  <p className="text-3xl font-bold text-emerald-900">85%</p>
                </div>
                <div className="bg-blue-50 p-6 rounded-2xl border border-blue-100">
                  <p className="text-blue-600 text-sm font-bold uppercase mb-1">Điểm TB</p>
                  <p className="text-3xl font-bold text-blue-900">7.2</p>
                </div>
                <div className="bg-amber-50 p-6 rounded-2xl border border-amber-100">
                  <p className="text-amber-600 text-sm font-bold uppercase mb-1">Khá/Giỏi</p>
                  <p className="text-3xl font-bold text-amber-900">62%</p>
                </div>
                <div className="bg-red-50 p-6 rounded-2xl border border-red-100">
                  <p className="text-red-600 text-sm font-bold uppercase mb-1">Dưới TB</p>
                  <p className="text-3xl font-bold text-red-900">15%</p>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                <div className="bg-gray-50 p-8 rounded-[2.5rem] border border-gray-100">
                  <h3 className="font-bold text-gray-800 mb-6 flex items-center gap-2">
                    <PieChart className="w-5 h-5 text-blue-500" /> Phân bố xếp loại
                  </h3>
                  <div className="h-[300px] w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart
                        data={[
                          { label: 'Giỏi', value: 25, color: '#10b981' },
                          { label: 'Khá', value: 37, color: '#3b82f6' },
                          { label: 'TB', value: 23, color: '#f59e0b' },
                          { label: 'Yếu', value: 15, color: '#ef4444' },
                        ]}
                        margin={{ top: 20, right: 30, left: 0, bottom: 0 }}
                      >
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e5e7eb" />
                        <XAxis dataKey="label" axisLine={false} tickLine={false} tick={{ fill: '#6b7280', fontSize: 12 }} />
                        <YAxis axisLine={false} tickLine={false} tick={{ fill: '#6b7280', fontSize: 12 }} />
                        <Tooltip 
                          cursor={{ fill: '#f3f4f6' }}
                          contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }}
                        />
                        <Bar dataKey="value" radius={[8, 8, 0, 0]} barSize={40}>
                          {[
                            { color: '#10b981' },
                            { color: '#3b82f6' },
                            { color: '#f59e0b' },
                            { color: '#ef4444' },
                          ].map((entry, index) => (
                            <Cell key={`cell-${index}`} fill={entry.color} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                  <div className="grid grid-cols-4 gap-2 mt-6">
                    {[
                      { label: 'Giỏi', color: 'bg-emerald-500' },
                      { label: 'Khá', color: 'bg-blue-500' },
                      { label: 'TB', color: 'bg-amber-500' },
                      { label: 'Yếu', color: 'bg-red-500' },
                    ].map((item) => (
                      <div key={item.label} className="flex items-center gap-1.5 justify-center">
                        <span className={`w-2.5 h-2.5 rounded-full ${item.color}`} />
                        <span className="text-xs font-bold text-gray-500">{item.label}</span>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="bg-gray-50 p-8 rounded-[2.5rem] border border-gray-100 flex flex-col justify-between">
                  <div>
                    <h3 className="font-bold text-gray-800 mb-6 flex items-center gap-2">
                      <Sparkles className="w-5 h-5 text-indigo-500" /> Nhận xét tổng quan
                    </h3>
                    <div className="space-y-4 text-sm text-gray-600 leading-relaxed">
                      <p>• <strong>Đánh giá chung:</strong> Đề thi có độ phân hóa tốt, bám sát ma trận và khung chương trình GDPT 2018.</p>
                      <p>• <strong>Kiến thức trọng tâm:</strong> Phổ điểm tập trung nhiều ở mức Khá và Trung bình, học sinh nắm vững kiến thức cơ bản.</p>
                      <p>• <strong>Lưu ý giảng dạy:</strong> Cần rèn luyện thêm kỹ năng làm bài tự luận vận dụng cao cho nhóm học sinh khá giỏi.</p>
                    </div>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'preview' && examData && (
            <motion.div 
              key="preview"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="max-w-5xl mx-auto space-y-8"
            >
              <div className="flex flex-nowrap overflow-x-auto items-center bg-white p-1.5 rounded-xl shadow-md sticky top-16 z-40 no-print gap-1.5 w-full [scrollbar-width:none] [&::-webkit-scrollbar]:hidden">
                <button 
                  onClick={() => setActiveTab('generate')}
                  className="px-2 py-1 rounded bg-gray-100 text-gray-600 font-bold hover:bg-gray-200 transition-all text-[11px] whitespace-nowrap shrink-0"
                >
                  Cấu hình
                </button>
                <button 
                  onClick={() => setIsEditing(!isEditing)}
                  className={cn(
                    "flex items-center gap-1 px-2 py-1 rounded font-bold transition-all text-[11px] whitespace-nowrap shrink-0",
                    isEditing ? "bg-amber-100 text-amber-700 border border-amber-200" : "bg-blue-50 text-blue-600 hover:bg-blue-100"
                  )}
                >
                  <Edit3 className="w-3 h-3" /> {isEditing ? "Xong (Lưu)" : "Sửa đề"}
                </button>
                <button 
                  onClick={() => {
                    setShowAnswerKey(!showAnswerKey);
                    if (showMatrixView) setShowMatrixView(false);
                  }}
                  className={cn(
                    "flex items-center gap-1 px-2 py-1 rounded font-bold transition-all text-[11px] whitespace-nowrap shrink-0",
                    showAnswerKey ? "bg-emerald-100 text-emerald-700 border border-emerald-200" : "bg-emerald-50 text-emerald-600 hover:bg-emerald-100"
                  )}
                >
                  <CheckCircle2 className="w-3 h-3" /> {showAnswerKey ? "Đề bài" : "Đáp án"}
                </button>
                <button 
                  onClick={() => {
                    setShowMatrixView(!showMatrixView);
                    if (showAnswerKey) setShowAnswerKey(false);
                  }}
                  className={cn(
                    "flex items-center gap-1 px-2 py-1 rounded font-bold transition-all text-[11px] whitespace-nowrap shrink-0",
                    showMatrixView ? "bg-purple-100 text-purple-700 border border-purple-200" : "bg-purple-50 text-purple-600 hover:bg-purple-100"
                  )}
                >
                  <BarChart3 className="w-3 h-3" /> {showMatrixView ? "Đề bài" : "Ma trận"}
                </button>
                <div className="flex items-center gap-1 px-2 py-1 rounded bg-blue-50 text-blue-700 font-bold border border-blue-100 text-[11px] whitespace-nowrap shrink-0">
                  Tổng điểm: {examData.sections.reduce((sum, s) => sum + s.questions.reduce((qSum, q) => qSum + (q.points || 0), 0), 0).toFixed(1)}/10
                </div>
                {showAnswerKey && (
                  <button 
                    onClick={downloadAnswerKeyWord}
                    className="flex items-center gap-1 px-2 py-1 rounded bg-indigo-50 text-indigo-700 font-bold hover:bg-indigo-100 transition-all text-[11px] border border-indigo-200 whitespace-nowrap shrink-0"
                  >
                    <FileText className="w-3 h-3" /> Đáp án (.docx)
                  </button>
                )}
                <button 
                  onClick={() => {
                    setCustomSaveTitle(examData?.header?.title || `Đề thi ${examData?.header?.subject || 'chưa đặt tên'} - Lớp ${grade}`);
                    setShowSaveNamingModal(true);
                  }}
                  disabled={saveExamLoading}
                  className="flex items-center gap-1 px-2 py-1 rounded bg-indigo-600 text-white font-bold hover:bg-indigo-700 shadow-sm transition-all text-[11px] disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  <Database className="w-3 h-3" /> {saveExamLoading ? 'Đang lưu...' : 'Lưu Kho đề'}
                </button>
                <button 
                  onClick={saveToGoogleSheets}
                  className="flex items-center gap-1 px-2 py-1 rounded bg-emerald-600 text-white font-bold hover:bg-emerald-700 shadow-sm transition-all text-[11px] whitespace-nowrap shrink-0"
                >
                  <FileSpreadsheet className="w-3 h-3" /> Lưu Sheets
                </button>
                <button 
                  onClick={downloadWord}
                  className="flex items-center gap-1 px-2 py-1 rounded bg-blue-50 text-blue-700 font-bold hover:bg-blue-100 shadow-sm transition-all text-[11px] border border-blue-200 whitespace-nowrap shrink-0"
                >
                  <FileDown className="w-3 h-3" /> Tải Word
                </button>
                <button 
                  onClick={downloadMatrixWord}
                  className="flex items-center gap-1 px-2 py-1 rounded bg-purple-50 text-purple-700 font-bold hover:bg-purple-100 shadow-sm transition-all text-[11px] border border-purple-200 whitespace-nowrap shrink-0"
                >
                  <Download className="w-3 h-3" /> Tải ma trận
                </button>
                <button 
                  onClick={() => window.print()}
                  className="flex items-center gap-1 px-2 py-1 rounded bg-blue-600 text-white font-bold hover:bg-blue-700 shadow-sm transition-all text-[11px] whitespace-nowrap shrink-0"
                >
                  <Printer className="w-3 h-3" /> In / PDF
                </button>
              </div>

              <div className="bg-white shadow-2xl rounded-sm p-12 min-h-[1000px] border border-gray-200 print:shadow-none print:border-none font-serif text-black" id="exam-paper">
                {showMatrixView ? (
                  <div className="space-y-8">
                    <div className="text-center mb-8 space-y-1">
                      <p className="uppercase font-bold">UBND XÃ: ....................</p>
                      <p className="uppercase font-bold">TRƯỜNG: ....................</p>
                      <h2 className="text-xl font-bold uppercase mt-4">MA TRẬN ĐỀ KIỂM TRA {period.toUpperCase()} - NĂM HỌC: 2025-2026</h2>
                      <p className="font-bold uppercase">MÔN {subject.toUpperCase()} LỚP {grade}</p>
                    </div>

                    <div className="overflow-x-auto">
                      <table className="w-full border-collapse border border-black text-[11px]">
                        <thead>
                          <tr>
                            <th rowSpan={3} className="border border-black p-1 w-8">STT</th>
                            <th rowSpan={3} className="border border-black p-1 w-24">Chủ đề</th>
                            <th rowSpan={3} className="border border-black p-1 w-32">Nội dung/Đơn vị kiến thức</th>
                            <th rowSpan={3} className="border border-black p-1">Yêu cầu cần đạt</th>
                            <th rowSpan={3} className="border border-black p-1 w-10">Số tiết</th>
                            <th rowSpan={3} className="border border-black p-1 w-10">Tỉ lệ</th>
                            <th colSpan={12} className="border border-black p-1">Trắc nghiệm</th>
                            <th colSpan={3} rowSpan={2} className="border border-black p-1">Tự luận</th>
                            <th rowSpan={3} className="border border-black p-1 w-10">Tổng số câu</th>
                            <th rowSpan={3} className="border border-black p-1 w-10">Tổng điểm</th>
                            <th rowSpan={3} className="border border-black p-1 w-10">Tỷ lệ %</th>
                          </tr>
                          <tr>
                            <th colSpan={3} className="border border-black p-1">Nhiều lựa chọn</th>
                            <th colSpan={3} className="border border-black p-1">Đúng sai</th>
                            <th colSpan={3} className="border border-black p-1">Nối cột</th>
                            <th colSpan={3} className="border border-black p-1">Điền khuyết</th>
                          </tr>
                          <tr>
                            <th className="border border-black p-1 w-6">NB</th>
                            <th className="border border-black p-1 w-6">TH</th>
                            <th className="border border-black p-1 w-6">VD</th>
                            <th className="border border-black p-1 w-6">NB</th>
                            <th className="border border-black p-1 w-6">TH</th>
                            <th className="border border-black p-1 w-6">VD</th>
                            <th className="border border-black p-1 w-6">NB</th>
                            <th className="border border-black p-1 w-6">TH</th>
                            <th className="border border-black p-1 w-6">VD</th>
                            <th className="border border-black p-1 w-6">NB</th>
                            <th className="border border-black p-1 w-6">TH</th>
                            <th className="border border-black p-1 w-6">VD</th>
                            <th className="border border-black p-1 w-6">NB</th>
                            <th className="border border-black p-1 w-6">TH</th>
                            <th className="border border-black p-1 w-6">VD</th>
                          </tr>
                        </thead>
                        <tbody>
                          {examData.matrix.map((row, idx) => (
                            <tr key={idx}>
                              <td className="border border-black p-1 text-center">{row.stt}</td>
                              <td className="border border-black p-1">{row.topic}</td>
                              <td className="border border-black p-1">{row.content}</td>
                              <td className="border border-black p-1">{row.learningOutcome}</td>
                              <td className="border border-black p-1 text-center">{row.lessons || ""}</td>
                              <td className="border border-black p-1 text-center">{row.ratio || ""}</td>
                              <td className="border border-black p-1 text-center">{row.mc.nb || ""}</td>
                              <td className="border border-black p-1 text-center">{row.mc.th || ""}</td>
                              <td className="border border-black p-1 text-center">{row.mc.vd || ""}</td>
                              <td className="border border-black p-1 text-center">{row.tf.nb || ""}</td>
                              <td className="border border-black p-1 text-center">{row.tf.th || ""}</td>
                              <td className="border border-black p-1 text-center">{row.tf.vd || ""}</td>
                              <td className="border border-black p-1 text-center">{row.match.nb || ""}</td>
                              <td className="border border-black p-1 text-center">{row.match.th || ""}</td>
                              <td className="border border-black p-1 text-center">{row.match.vd || ""}</td>
                              <td className="border border-black p-1 text-center">{row.fill.nb || ""}</td>
                              <td className="border border-black p-1 text-center">{row.fill.th || ""}</td>
                              <td className="border border-black p-1 text-center">{row.fill.vd || ""}</td>
                              <td className="border border-black p-1 text-center">{row.essay.nb || ""}</td>
                              <td className="border border-black p-1 text-center">{row.essay.th || ""}</td>
                              <td className="border border-black p-1 text-center">{row.essay.vd || ""}</td>
                              <td className="border border-black p-1 text-center font-bold">{row.totalQuestions}</td>
                              <td className="border border-black p-1 text-center font-bold">{row.totalPoints}</td>
                              <td className="border border-black p-1 text-center font-bold">{row.percentage}%</td>
                            </tr>
                          ))}
                          <tr className="font-bold bg-gray-50">
                            <td colSpan={6} className="border border-black p-1 text-center">Tổng</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.mc.nb, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.mc.th, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.mc.vd, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.tf.nb, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.tf.th, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.tf.vd, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.match.nb, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.match.th, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.match.vd, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.fill.nb, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.fill.th, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.fill.vd, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.essay.nb, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.essay.th, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.essay.vd, 0) || ""}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.totalQuestions, 0)}</td>
                            <td className="border border-black p-1 text-center">{examData.matrix.reduce((sum, r) => sum + r.totalPoints, 0).toFixed(2)}</td>
                            <td className="border border-black p-1 text-center">100%</td>
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : showAnswerKey ? (
                  <div className="space-y-8">
                    <div className="text-center mb-8 space-y-2">
                      <h2 className="text-xl font-bold uppercase">HƯỚNG DẪN CHẤM VÀ ĐÁP ÁN</h2>
                      <p className="font-bold uppercase">MÔN: {subject.replace(/^MÔN:\s*/i, '').replace(/\s*-\s*LỚP\s*\d+$/i, '').toUpperCase()} - LỚP {grade}</p>
                      <p className="font-bold uppercase">{period.toUpperCase()}</p>
                    </div>

                    <table className="w-full border-collapse border border-black">
                      <thead>
                        <tr className="bg-gray-100">
                          <th className="border border-black p-2 w-20">Câu</th>
                          <th className="border border-black p-2">Đáp án / Hướng dẫn chấm</th>
                          <th className="border border-black p-2 w-24">Điểm</th>
                        </tr>
                      </thead>
                      <tbody>
                        {examData.sections.flatMap((s, sIdx) => s.questions.map((q, qIdx) => ({ ...q, sIdx, qIdx }))).map((q, idx) => (
                          <tr key={idx}>
                            <td className="border border-black p-2 text-center font-bold">{q.id}</td>
                            <td className="border border-black p-2">
                              <div 
                                className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                contentEditable={isEditing}
                                suppressContentEditableWarning={true}
                                onBlur={(e) => updateExamData(q.sIdx, q.qIdx, 'answer', e.currentTarget.textContent)}
                              >
                                {q.type === 'mc' && q.subQuestions ? (
                                  <div className="space-y-1">
                                    {q.subQuestions.map((sub, sIdx) => (
                                      <p key={sIdx}>
                                        <span className="font-medium">{sub.label.replace(/\.$/, '')}.</span>{" "}{sub.answer || "(Trống)"}
                                      </p>
                                    ))}
                                  </div>
                                ) : (
                                  <p>{q.answer || (q.type === 'essay' || q.type === 'practice' ? "Hướng dẫn chấm chi tiết..." : "(Chưa có đáp án)")}</p>
                                )}
                              </div>
                            </td>
                            <td className="border border-black p-2 text-center">
                              <span
                                className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                contentEditable={isEditing}
                                suppressContentEditableWarning={true}
                                onBlur={(e) => updateExamData(q.sIdx, q.qIdx, 'points', Number(e.currentTarget.textContent))}
                              >
                                {q.points}
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    
                    <div className="mt-8 italic text-sm">
                      * Lưu ý: Đối với các câu hỏi tự luận hoặc thực hành, giáo viên linh hoạt chấm điểm dựa trên mức độ hoàn thành của học sinh.
                    </div>
                  </div>
                ) : (
                  <>
                    {/* Header Section */}
                <div className="grid grid-cols-2 mb-8">
                  <div className="text-center space-y-1">
                    <p className="uppercase text-sm">ỦY BAN NHÂN DÂN XÃ ....................</p>
                    <p className="uppercase font-bold text-sm">TRƯỜNG: ...........................................</p>
                    <div className="w-32 h-[1px] bg-black mx-auto mt-2" />
                  </div>
                  <div className="text-center space-y-1 flex flex-col justify-center">
                    {/* Motto removed as requested */}
                  </div>
                </div>

                <div className="text-center mb-8 space-y-2">
                  <h2 
                    className={cn("text-xl font-bold uppercase", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                    contentEditable={isEditing}
                    suppressContentEditableWarning={true}
                  >
                    {examData.header.title}
                  </h2>
                  <p 
                    className={cn("font-bold uppercase", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                    contentEditable={isEditing}
                    suppressContentEditableWarning={true}
                    onBlur={(e) => updateExamData(-1, -1, 'subject', e.currentTarget.textContent)}
                  >
                    MÔN: {examData.header.subject.replace(/^MÔN:\s*/i, '').replace(/\s*-\s*LỚP\s*\d+$/i, '')} - LỚP {grade}
                  </p>
                  <p 
                    className={cn("font-bold", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                    contentEditable={isEditing}
                    suppressContentEditableWarning={true}
                    onBlur={(e) => updateExamData(-1, -1, 'year', e.currentTarget.textContent)}
                  >
                    NĂM HỌC: {examData.header.year.replace(/^NĂM HỌC:\s*/i, '')}
                  </p>
                  <p 
                    className={cn("italic", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                    contentEditable={isEditing}
                    suppressContentEditableWarning={true}
                    onBlur={(e) => updateExamData(-1, -1, 'time', e.currentTarget.textContent)}
                  >
                    Thời gian làm bài: {examData.header.time.replace(/^Thời gian:\s*/i, '')} (không kể thời gian giao đề)
                  </p>
                </div>

                <div className="mb-8 space-y-4">
                  <div className="flex justify-between">
                    <p className="font-bold">Họ và tên học sinh: .........................................................................</p>
                    <p className="font-bold">Lớp: ...................</p>
                  </div>

                  {/* Grading Table */}
                  <table className="w-full border-collapse border border-black mb-8">
                    <thead>
                      <tr>
                        <th className="border border-black p-2 text-center font-bold w-1/3" colSpan={2}>Phần ghi điểm</th>
                        <th className="border border-black p-2 text-center font-bold w-2/3" rowSpan={2}>Nhận xét của giáo viên</th>
                      </tr>
                      <tr>
                        <th className="border border-black p-2 text-center font-bold w-1/6">Bằng số</th>
                        <th className="border border-black p-2 text-center font-bold w-1/6">Bằng chữ</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-black h-24"></td>
                        <td className="border border-black h-24"></td>
                        <td className="border border-black h-24"></td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                {/* Questions Section */}
                <div className="space-y-8">
                  {examData.sections.map((section, sIdx) => (
                    <React.Fragment key={sIdx}>
                      <h3 
                        className={cn("font-bold text-lg uppercase mt-6 mb-4", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                        contentEditable={isEditing}
                        suppressContentEditableWarning={true}
                        onBlur={(e) => {
                          const newData = JSON.parse(JSON.stringify(examData));
                          newData.sections[sIdx].title = e.currentTarget.textContent;
                          setExamData(newData);
                        }}
                      >
                        {section.title}
                      </h3>
                          {section.questions.map((q, qIdx) => (
                            <div key={qIdx} className="space-y-4">
                              <div className="space-y-2">
                                <p className="text-justify leading-relaxed">
                                  <span className="font-bold">Câu {q.id}</span> <span className="italic">({q.points} điểm)</span>:{" "}
                                  <span 
                                    className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1 ml-1")}
                                    contentEditable={isEditing}
                                    suppressContentEditableWarning={true}
                                    onBlur={(e) => updateExamData(sIdx, qIdx, 'content', e.currentTarget.textContent)}
                                  >
                                    {q.type === 'fill' ? "Em hãy chọn từ thích hợp để điền vào chỗ trống:" : q.content.replace(/^[:\s]+/, '')}
                                  </span>
                                </p>
                                
                                {/* Sub-questions for MC and TF type */}
                                {(q.type === 'mc' || q.type === 'tf') && q.subQuestions && (
                                  <div className="space-y-4 pl-4">
                                    {q.subQuestions.map((sub, subIdx) => (
                                      <div key={subIdx} className="space-y-2">
                                        <p className="text-justify leading-relaxed">
                                          {sub.label.replace(/\.$/, '')}.{" "}
                                          <span 
                                            className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1 ml-1")}
                                            contentEditable={isEditing}
                                            suppressContentEditableWarning={true}
                                            onBlur={(e) => updateExamData(sIdx, qIdx, 'subContent', e.currentTarget.textContent, subIdx)}
                                          >
                                            {sub.content}
                                          </span>
                                        </p>
                                        {sub.options && (
                                          <div className="grid grid-cols-1 gap-1 exam-option">
                                            {sub.options.map((opt, optIdx) => (
                                              <p 
                                                key={optIdx}
                                                className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                                contentEditable={isEditing}
                                                suppressContentEditableWarning={true}
                                                onBlur={(e) => updateExamData(sIdx, qIdx, 'subOption', e.currentTarget.textContent, subIdx, optIdx)}
                                              >
                                                {opt}
                                              </p>
                                            ))}
                                          </div>
                                        )}
                                      </div>
                                    ))}
                                  </div>
                                )}
    
                                {/* Standard options for other types if no sub-questions */}
                                {q.type !== 'mc' && q.options && (
                                  <div className="mt-2">
                                    {q.type === 'match' ? (
                                      <div className="grid grid-cols-2 gap-8 pl-4">
                                        <div className="space-y-2">
                                          <p className="font-bold underline mb-2">Cột A</p>
                                          {q.options.filter(opt => /^\d+\./.test(opt)).map((opt, optIdx) => (
                                            <p 
                                              key={optIdx}
                                              className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                              contentEditable={isEditing}
                                              suppressContentEditableWarning={true}
                                              onBlur={(e) => updateExamData(sIdx, qIdx, 'option', e.currentTarget.textContent, undefined, q.options!.indexOf(opt))}
                                            >
                                              {opt}
                                            </p>
                                          ))}
                                        </div>
                                        <div className="space-y-2">
                                          <p className="font-bold underline mb-2">Cột B</p>
                                          {q.options.filter(opt => /^[a-z]\./.test(opt)).map((opt, optIdx) => (
                                            <p 
                                              key={optIdx}
                                              className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                              contentEditable={isEditing}
                                              suppressContentEditableWarning={true}
                                              onBlur={(e) => updateExamData(sIdx, qIdx, 'option', e.currentTarget.textContent, undefined, q.options!.indexOf(opt))}
                                            >
                                              {opt}
                                            </p>
                                          ))}
                                        </div>
                                      </div>
                                    ) : q.type === 'fill' ? (
                                      <div className="pl-4 space-y-4">
                                        <div className="border border-dashed border-gray-400 p-2 rounded-md inline-block italic">
                                          Từ gợi ý: 
                                          <span 
                                            className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1 ml-1")}
                                            contentEditable={isEditing}
                                            suppressContentEditableWarning={true}
                                            onBlur={(e) => updateExamData(sIdx, qIdx, 'options', e.currentTarget.textContent?.split(',').map(s => s.trim()))}
                                          >
                                            {q.options.join(', ')}
                                          </span>
                                        </div>
                                        <p 
                                          className={cn("leading-loose text-justify", isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                          contentEditable={isEditing}
                                          suppressContentEditableWarning={true}
                                          onBlur={(e) => updateExamData(sIdx, qIdx, 'content', e.currentTarget.textContent)}
                                        >
                                          {q.content}
                                        </p>
                                      </div>
                                    ) : (
                                      <div className="grid grid-cols-1 gap-2 exam-option pl-8">
                                        {q.options.map((opt, optIdx) => (
                                          <p 
                                            key={optIdx}
                                            className={cn(isEditing && "bg-amber-50 outline-dashed outline-1 outline-amber-300 p-1")}
                                            contentEditable={isEditing}
                                            suppressContentEditableWarning={true}
                                            onBlur={(e) => updateExamData(sIdx, qIdx, 'option', e.currentTarget.textContent, undefined, optIdx)}
                                          >
                                            {opt}
                                          </p>
                                        ))}
                                      </div>
                                    )}
                                  </div>
                                )}
    
                                {(q.type === 'essay' || q.type === 'practice') && (
                                  <div className={cn("mt-4 h-32 border border-gray-200 rounded-sm", isEditing && "bg-amber-50")} />
                                )}
                              </div>
                            </div>
                          ))}
                        </React.Fragment>
                      ))}
                    </div>
                  </>
                )}
              </div>
            </motion.div>
          )}
          {activeTab === 'admin' && isAdmin && (
            <motion.div 
              key="admin"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              className="max-w-6xl mx-auto pt-4 space-y-8"
            >
              {/* Pending Approval Highlight */}
              {pendingUsersCount > 0 && (
                <div className="bg-amber-50 border-2 border-amber-200 rounded-[2.5rem] p-8 shadow-lg animate-in fade-in slide-in-from-top-4 duration-500">
                  <div className="flex items-center gap-4 mb-6">
                    <div className="bg-amber-500 p-3 rounded-2xl shadow-lg shadow-amber-200">
                      <AlertCircle className="w-8 h-8 text-white" />
                    </div>
                    <div>
                      <h3 className="text-2xl font-black text-amber-900 tracking-tight">Cần phê duyệt ngay!</h3>
                      <p className="text-amber-700 font-medium">Có {pendingUsersCount} giáo viên mới đang chờ bạn cấp quyền truy cập.</p>
                    </div>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                    {allUsers.filter(u => u.status === 'pending').map(u => (
                      <div key={u.id} className="bg-white p-4 rounded-2xl border border-amber-100 shadow-sm flex items-center justify-between group hover:border-amber-300 transition-all">
                        <div className="flex items-center gap-3">
                          <div className="w-10 h-10 rounded-full bg-amber-100 flex items-center justify-center text-amber-600 font-bold">
                            {u.fullName?.[0] || u.email?.[0] || '?'}
                          </div>
                          <div className="overflow-hidden">
                            <p className="text-sm font-bold text-gray-900 truncate">{u.fullName || u.email}</p>
                            <p className="text-[10px] text-gray-500 truncate">{u.schoolName || 'Chưa rõ trường'}</p>
                          </div>
                        </div>
                        <button 
                          onClick={async () => {
                            await setDoc(doc(db, 'users', u.id), { status: 'approved' }, { merge: true });
                          }}
                          className="bg-amber-500 text-white p-2 rounded-xl hover:bg-amber-600 transition-colors shadow-md shadow-amber-100"
                          title="Phê duyệt nhanh"
                        >
                          <CheckCircle2 className="w-4 h-4" />
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* User Management Section */}
              <div className="bg-white rounded-[2.5rem] p-10 border border-gray-100 shadow-sm">
                <div className="flex items-center justify-between mb-8">
                  <div>
                    <h2 className="text-3xl font-bold text-gray-900">Quản lý Người dùng</h2>
                    <p className="text-gray-500">Phê duyệt hoặc khóa tài khoản người dùng.</p>
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="bg-blue-50 px-4 py-2 rounded-xl text-blue-700 font-bold text-sm">
                      Tổng số: {allUsers.length}
                    </div>
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b border-gray-100">
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Người dùng</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Thông tin</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Trạng thái</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest text-right">Thao tác</th>
                      </tr>
                    </thead>
                    <tbody>
                      {allUsers.map((u) => (
                        <tr key={u.id} className="border-b border-gray-50 hover:bg-gray-50 transition-colors">
                          <td className="py-4 px-4">
                            <div className="flex items-center gap-3">
                              <div className="w-10 h-10 rounded-full bg-blue-100 flex items-center justify-center text-blue-600 font-bold">
                                {u.fullName?.[0] || u.email?.[0] || '?'}
                              </div>
                              <div>
                                <p className="text-sm font-bold text-gray-900">{u.fullName || 'Chưa cập nhật'}</p>
                                <p className="text-[10px] text-gray-400">{u.email}</p>
                              </div>
                            </div>
                          </td>
                          <td className="py-4 px-4">
                            <div className="space-y-1">
                              <p className="text-xs text-gray-600">Trường: {u.schoolName || 'N/A'}</p>
                              <p className="text-[10px] text-gray-400">SĐT: {u.phoneNumber || 'N/A'}</p>
                            </div>
                          </td>
                          <td className="py-4 px-4">
                            <span className={cn(
                              "px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider",
                              u.status === 'approved' ? "bg-emerald-100 text-emerald-700" :
                              u.status === 'pending' ? "bg-amber-100 text-amber-700" :
                              "bg-red-100 text-red-700"
                            )}>
                              {u.status === 'approved' ? 'Đã duyệt' : u.status === 'pending' ? 'Chờ duyệt' : 'Đã khóa'}
                            </span>
                          </td>
                          <td className="py-4 px-4 text-right">
                            <div className="flex items-center justify-end gap-2">
                              {u.status !== 'approved' && (
                                <button 
                                  onClick={async () => {
                                    if (confirm(`Phê duyệt cho ${u.email}?`)) {
                                      await setDoc(doc(db, 'users', u.id), { status: 'approved' }, { merge: true });
                                    }
                                  }}
                                  className="p-2 bg-emerald-50 text-emerald-600 rounded-lg hover:bg-emerald-100 transition-colors"
                                  title="Phê duyệt"
                                >
                                  <CheckCircle2 className="w-4 h-4" />
                                </button>
                              )}
                              {u.status !== 'blocked' && u.email !== 'viquynhnhu1990@gmail.com' && (
                                <button 
                                  onClick={async () => {
                                    if (confirm(`Khóa tài khoản ${u.email}?`)) {
                                      await setDoc(doc(db, 'users', u.id), { status: 'blocked' }, { merge: true });
                                    }
                                  }}
                                  className="p-2 bg-red-50 text-red-600 rounded-lg hover:bg-red-100 transition-colors"
                                  title="Khóa"
                                >
                                  <XCircle className="w-4 h-4" />
                                </button>
                              )}
                              {u.status === 'blocked' && (
                                <button 
                                  onClick={async () => {
                                    await setDoc(doc(db, 'users', u.id), { status: 'pending' }, { merge: true });
                                  }}
                                  className="p-2 bg-amber-50 text-amber-600 rounded-lg hover:bg-amber-100 transition-colors"
                                  title="Mở khóa (về chờ duyệt)"
                                >
                                  <Clock className="w-4 h-4" />
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="bg-white rounded-[2.5rem] p-10 border border-gray-100 shadow-sm">
                <div className="flex items-center justify-between mb-8">
                  <div>
                    <h2 className="text-3xl font-bold text-gray-900">Nhật ký Hoạt động</h2>
                    <p className="text-gray-500">Theo dõi lượt truy cập và hoạt động của người dùng.</p>
                  </div>
                  <div className="bg-blue-100 px-4 py-2 rounded-xl text-blue-700 font-bold text-sm">
                    Admin: {user?.email}
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b border-gray-100">
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Thời gian</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Người dùng</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Hành động</th>
                        <th className="py-4 px-4 text-xs font-bold text-gray-400 uppercase tracking-widest">Thông tin chi tiết</th>
                      </tr>
                    </thead>
                    <tbody>
                      {usageStats.map((log) => (
                        <tr key={log.id} className="border-b border-gray-50 hover:bg-gray-50 transition-colors">
                          <td className="py-4 px-4 text-sm text-gray-600">
                            {log.timestamp?.toDate ? log.timestamp.toDate().toLocaleString('vi-VN') : 'Đang cập nhật...'}
                          </td>
                          <td className="py-4 px-4">
                            <p className="text-sm font-bold text-gray-900">{log.email}</p>
                            <p className="text-[10px] text-gray-400 font-mono">{log.uid}</p>
                          </td>
                          <td className="py-4 px-4">
                            <span className={cn(
                              "px-2 py-1 rounded-md text-[10px] font-bold uppercase",
                              log.event === 'login' ? "bg-emerald-100 text-emerald-700" : "bg-blue-100 text-blue-700"
                            )}>
                              {log.event}
                            </span>
                          </td>
                          <td className="py-4 px-4 text-sm text-gray-500">
                            <div className="space-y-1">
                              {log.details && <p className="italic">{log.details}</p>}
                              {log.fullName && <p className="text-xs font-bold text-gray-700">Họ tên: {log.fullName}</p>}
                              {log.phoneNumber && <p className="text-[10px]">SĐT: {log.phoneNumber}</p>}
                              {log.schoolName && <p className="text-[10px]">Trường: {log.schoolName}</p>}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {usageStats.length === 0 && (
                    <div className="py-20 text-center text-gray-400 italic">
                      Chưa có dữ liệu thống kê.
                    </div>
                  )}
                </div>
              </div>

              {/* Feedback Section */}
              <div className="bg-white rounded-[2.5rem] p-10 border border-gray-100 shadow-sm">
                <div className="flex items-center justify-between mb-8">
                  <div>
                    <h2 className="text-3xl font-bold text-gray-900">Đánh giá từ người dùng</h2>
                    <p className="text-gray-500">Xem nhận xét và mức độ hài lòng của giáo viên.</p>
                  </div>
                  <div className="flex items-center gap-2">
                    <div className="bg-amber-100 px-4 py-2 rounded-xl text-amber-700 font-bold text-sm flex items-center gap-2">
                      <Star className="w-4 h-4 fill-amber-500 text-amber-500" />
                      Trung bình: {feedbacks.length > 0 ? (feedbacks.reduce((acc, curr) => acc + curr.rating, 0) / feedbacks.length).toFixed(1) : 0} / 5
                    </div>
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  {feedbacks.map((fb) => (
                    <div key={fb.id} className="p-6 rounded-3xl bg-gray-50 border border-gray-100 space-y-4">
                      <div className="flex items-center justify-between">
                        <div className="flex items-center gap-3">
                          <div className="w-10 h-10 rounded-full bg-blue-100 flex items-center justify-center text-blue-600 font-bold">
                            {fb.displayName?.[0] || fb.email?.[0] || '?'}
                          </div>
                          <div>
                            <p className="text-sm font-bold text-gray-900">{fb.displayName || fb.email}</p>
                            <p className="text-[10px] text-gray-400">{fb.timestamp?.toDate ? fb.timestamp.toDate().toLocaleString('vi-VN') : ''}</p>
                          </div>
                        </div>
                        <div className="flex gap-0.5">
                          {[1, 2, 3, 4, 5].map((s) => (
                            <Star 
                              key={s} 
                              className={cn(
                                "w-3.5 h-3.5",
                                s <= fb.rating ? "fill-amber-400 text-amber-400" : "text-gray-200"
                              )} 
                            />
                          ))}
                        </div>
                      </div>
                      <p className="text-sm text-gray-600 italic leading-relaxed">"{fb.comment}"</p>
                    </div>
                  ))}
                </div>
                {feedbacks.length === 0 && (
                  <div className="py-20 text-center text-gray-400 italic">
                    Chưa có đánh giá nào.
                  </div>
                )}
              </div>
            </motion.div>
          )}
          {activeTab === 'settings' && (
            <Settings />
          )}
          {activeTab === 'warehouse' && (
            <motion.div 
              initial={{ opacity: 0, y: 15 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-8"
            >
              {/* Header Title Section */}
              <div className="bg-gradient-to-r from-blue-600 to-indigo-700 rounded-3xl p-8 text-white relative overflow-hidden shadow-xl">
                <div className="relative z-10 max-w-3xl space-y-3">
                  <span className="bg-white/20 text-white text-[10px] font-black uppercase tracking-widest px-3 py-1 rounded-full backdrop-blur-sm shadow-inner inline-block">
                    Hệ thống lưu trữ
                  </span>
                  <h2 className="text-3xl md:text-4xl font-black uppercase tracking-tight leading-none font-display">
                    Kho Đề Thi Thông Minh
                  </h2>
                  <p className="text-blue-100 text-sm md:text-base opacity-95 leading-relaxed">
                    Nơi lưu trữ tất cả các đề thi mà bạn đã tạo cùng với đáp án chi tiết và ma trận kiến thức. Bạn có thể dễ dàng quản lý, xem lại và tải xuống bất cứ lúc nào.
                  </p>
                </div>
                {/* Decorative background elements */}
                <div className="absolute top-0 right-0 w-80 h-80 bg-white/5 rounded-full -mr-40 -mt-45 blur-3xl"></div>
                <div className="absolute -bottom-10 right-10 opacity-15">
                  <Archive className="w-56 h-56 text-white" />
                </div>
              </div>

              {/* Filters Panel */}
              <div className="bg-white rounded-3xl p-6 border border-gray-100 shadow-xl shadow-gray-200/30 flex flex-col md:flex-row gap-4 items-center justify-between">
                <div className="w-full md:w-1/3 relative">
                  <input 
                    type="text"
                    value={warehouseSearch}
                    onChange={(e) => setWarehouseSearch(e.target.value)}
                    placeholder="Tìm kiếm theo tiêu đề hoặc môn học..."
                    className="w-full pl-11 pr-4 py-3 rounded-2xl border border-gray-100 bg-gray-50/50 outline-none focus:ring-2 focus:ring-blue-500 font-bold text-gray-700 text-sm placeholder-gray-400"
                  />
                  <div className="absolute left-4 top-1/2 -translate-y-1/2">
                    <svg className="w-4 h-4 text-gray-400" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                      <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z" />
                    </svg>
                  </div>
                </div>

                <div className="w-full md:w-auto flex flex-col sm:flex-row gap-3">
                  {/* Grade Filter */}
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-black text-gray-400 uppercase tracking-wider">Khối lớp:</span>
                    <select
                      value={warehouseGradeFilter}
                      onChange={(e) => setWarehouseGradeFilter(e.target.value)}
                      className="px-4 py-2.5 rounded-xl border border-gray-100 bg-gray-50/50 outline-none focus:ring-2 focus:ring-blue-500 font-bold text-gray-700 text-sm"
                    >
                      <option value="all">Tất cả các lớp</option>
                      <option value="1">Lớp 1</option>
                      <option value="2">Lớp 2</option>
                      <option value="3">Lớp 3</option>
                      <option value="4">Lớp 4</option>
                      <option value="5">Lớp 5</option>
                    </select>
                  </div>

                  {/* Subject Filter */}
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-black text-gray-400 uppercase tracking-wider">Môn học:</span>
                    <select
                      value={warehouseSubjectFilter}
                      onChange={(e) => setWarehouseSubjectFilter(e.target.value)}
                      className="px-4 py-2.5 rounded-xl border border-gray-100 bg-gray-50/50 outline-none focus:ring-2 focus:ring-blue-500 font-bold text-gray-700 text-sm"
                    >
                      <option value="all">Tất cả môn học</option>
                      <option value="Tin học">Tin học</option>
                      <option value="Toán">Toán</option>
                      <option value="Tiếng Anh">Tiếng Anh</option>
                      <option value="Khoa học">Khoa học</option>
                      <option value="Lịch sử & Địa lý">Lịch sử & Địa lý</option>
                      <option value="Công nghệ">Công nghệ</option>
                    </select>
                  </div>

                  {/* Admin toggle to view all saved exams */}
                  {isAdmin && (
                    <div className="flex items-center gap-2 sm:border-l border-gray-200 sm:pl-3 pt-2 sm:pt-0">
                      <label className="flex items-center gap-2 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={showAllExamsAdmin}
                          onChange={(e) => setShowAllExamsAdmin(e.target.checked)}
                          className="w-4 h-4 text-blue-600 border-gray-300 rounded focus:ring-blue-500"
                        />
                        <span className="text-xs font-black text-gray-500 uppercase tracking-wider">Xem tất cả đề hệ thống</span>
                      </label>
                    </div>
                  )}
                </div>
              </div>

              {/* Saved Exams List */}
              <div className="space-y-4">
                {(() => {
                  const filteredExams = savedExams.filter(exam => {
                    const matchesSearch = (exam.title || '').toLowerCase().includes(warehouseSearch.toLowerCase()) || 
                                          (exam.subject || '').toLowerCase().includes(warehouseSearch.toLowerCase());
                    const matchesGrade = warehouseGradeFilter === 'all' || exam.grade === warehouseGradeFilter;
                    const matchesSubject = warehouseSubjectFilter === 'all' || exam.subject === warehouseSubjectFilter;
                    return matchesSearch && matchesGrade && matchesSubject;
                  });

                  if (savedExams.length === 0) {
                    return (
                      <div className="bg-white rounded-3xl py-20 text-center border border-gray-50 shadow-sm flex flex-col items-center justify-center space-y-4">
                        <div className="bg-gray-50 p-4 rounded-2xl">
                          <Archive className="w-8 h-8 text-gray-400" />
                        </div>
                        <div>
                          <p className="font-bold text-gray-500 text-sm">Kho lưu trữ đang trống</p>
                          <p className="text-xs text-gray-400">Hãy tạo và lưu các đề thi của bạn để chúng xuất hiện tại đây.</p>
                        </div>
                      </div>
                    );
                  }

                  if (filteredExams.length === 0) {
                    return (
                      <div className="bg-white rounded-3xl py-20 text-center border border-gray-50 shadow-sm flex flex-col items-center justify-center space-y-4">
                        <div className="bg-gray-50 p-4 rounded-2xl">
                          <Search className="w-8 h-8 text-gray-400" />
                        </div>
                        <div>
                          <p className="font-bold text-gray-500 text-sm">Không tìm thấy đề thi phù hợp</p>
                          <p className="text-xs text-gray-400">Vui lòng thử lại với các tiêu chí tìm kiếm hoặc bộ lọc khác.</p>
                        </div>
                      </div>
                    );
                  }

                  return filteredExams.map((exam) => {
                    const dateObj = exam.createdAt?.toDate ? exam.createdAt.toDate() : new Date();
                    const formattedDate = dateObj.toLocaleDateString('vi-VN', {
                      year: 'numeric',
                      month: 'long',
                      day: 'numeric',
                      hour: '2-digit',
                      minute: '2-digit'
                    });

                    const subjectColorClasses = {
                      'Tin học': { bg: 'bg-green-50 text-green-700 border-green-200', tag: 'bg-green-600' },
                      'Toán': { bg: 'bg-blue-50 text-blue-700 border-blue-200', tag: 'bg-blue-600' },
                      'Tiếng Anh': { bg: 'bg-indigo-50 text-indigo-700 border-indigo-200', tag: 'bg-indigo-600' },
                      'Khoa học': { bg: 'bg-amber-50 text-amber-700 border-amber-200', tag: 'bg-amber-600' },
                      'Lịch sử & Địa lý': { bg: 'bg-rose-50 text-rose-700 border-rose-200', tag: 'bg-rose-600' },
                      'Công nghệ': { bg: 'bg-teal-50 text-teal-700 border-teal-200', tag: 'bg-teal-600' }
                    };

                    const styleConfig = (subjectColorClasses as any)[exam.subject] || { bg: 'bg-gray-50 text-gray-700 border-gray-200', tag: 'bg-gray-600' };

                    return (
                      <motion.div
                        key={exam.id}
                        initial={{ opacity: 0, y: 10 }}
                        animate={{ opacity: 1, y: 0 }}
                        exit={{ opacity: 0, y: -10 }}
                        className="bg-white rounded-3xl p-6 border border-gray-100 shadow-xl shadow-gray-200/20 hover:shadow-gray-200/40 transition-all flex flex-col lg:flex-row gap-6 items-start lg:items-center justify-between"
                      >
                        <div className="space-y-3 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className={`px-3 py-1 rounded-full text-[11px] font-black border uppercase tracking-wider ${styleConfig.bg}`}>
                              {exam.subject || 'Đề thi'}
                            </span>
                            <span className="bg-gray-50 text-gray-500 border border-gray-200 px-3 py-1 rounded-full text-[11px] font-black uppercase tracking-wider">
                              Lớp {exam.grade}
                            </span>
                            <span className="text-gray-400 text-xs flex items-center gap-1 font-semibold ml-2">
                              <Calendar className="w-3.5 h-3.5" />
                              {formattedDate}
                            </span>
                          </div>

                          <h4 className="text-lg font-black text-gray-800 leading-snug">
                            {exam.title}
                          </h4>

                          <div className="flex flex-wrap gap-4 text-xs font-bold text-gray-400">
                            {exam.school && <span>🏫 Trường: {exam.school}</span>}
                            {exam.year && <span>📅 Năm học: {exam.year}</span>}
                            {exam.time && <span>⏱️ Thời gian: {exam.time}</span>}
                          </div>
                        </div>

                        {/* Interactive download/preview operations */}
                        <div className="flex flex-wrap gap-2 shrink-0 w-full lg:w-auto border-t lg:border-t-0 pt-4 lg:pt-0 border-gray-50">
                          {/* Xem & Edit */}
                          <button
                            onClick={() => handleLoadExam(exam)}
                            className="flex-1 sm:flex-initial flex items-center justify-center gap-1.5 px-4 py-2.5 rounded-xl font-black text-xs text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-100 transition-colors"
                          >
                            <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z" />
                              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M2.458 12C3.732 7.943 7.523 5 12 5c4.478 0 8.268 2.943 9.542 7-1.274 4.057-5.064 7-9.542 7-4.477 0-8.268-2.943-9.542-7z" />
                            </svg>
                            Xem đề / Tải về
                          </button>

                          {/* Quick downloads */}
                          <button
                            onClick={() => handleDownloadSavedExamDirectly(exam, 'exam')}
                            className="flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl font-black text-xs text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-100 transition-colors"
                            title="Tải nhanh file Đề thi Word"
                          >
                            <FileDown className="w-4 h-4" /> Đề (.docx)
                          </button>

                          <button
                            onClick={() => handleDownloadSavedExamDirectly(exam, 'answer')}
                            className="flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl font-black text-xs text-indigo-700 bg-indigo-50 hover:bg-indigo-100 border border-indigo-100 transition-colors"
                            title="Tải nhanh file Đáp án Word"
                          >
                            <FileText className="w-4 h-4" /> Đáp án (.docx)
                          </button>

                          <button
                            onClick={() => handleDownloadSavedExamDirectly(exam, 'matrix')}
                            className="flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl font-black text-xs text-purple-700 bg-purple-50 hover:bg-purple-100 border border-purple-100 transition-colors"
                            title="Tải nhanh file Ma trận Word"
                          >
                            <Download className="w-4 h-4" /> Ma trận (.docx)
                          </button>

                          {/* Delete from library */}
                          <button
                            onClick={() => handleDeleteExam(exam.id, exam.title)}
                            className="flex items-center justify-center p-2.5 rounded-xl text-red-500 bg-red-50 hover:bg-red-100 border border-red-50 transition-colors"
                            title="Xóa đề thi khỏi Kho"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      </motion.div>
                    );
                  });
                })()}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      )}
    </main>

      <Footer />
      
      {/* New User Toast Notification for Admin */}
      <AnimatePresence>
        {isAdmin && showNewUserToast && (
          <motion.div 
            initial={{ opacity: 0, x: 100 }}
            animate={{ opacity: 1, x: 0 }}
            exit={{ opacity: 0, x: 100 }}
            className="fixed bottom-10 right-10 z-[150] bg-amber-500 text-white p-6 rounded-[2rem] shadow-2xl flex items-center gap-4 border-4 border-white cursor-pointer"
            onClick={() => {
              setActiveTab('admin');
              setShowNewUserToast(false);
            }}
          >
            <div className="bg-white p-2 rounded-xl">
              <Plus className="w-6 h-6 text-amber-500" />
            </div>
            <div>
              <p className="font-black text-sm uppercase tracking-widest">Người dùng mới!</p>
              <p className="text-xs opacity-90">Có giáo viên mới đang chờ bạn phê duyệt.</p>
            </div>
          </motion.div>
        )}
      </AnimatePresence>

      {/* Save Exam Naming Modal */}
      <AnimatePresence>
        {showSaveNamingModal && (
          <div className="fixed inset-0 z-[120] flex items-center justify-center p-4 bg-black/60 backdrop-blur-md no-print">
            <motion.div 
              initial={{ opacity: 0, y: 50, scale: 0.9 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, scale: 0.9 }}
              className="bg-white rounded-[2.5rem] shadow-2xl w-full max-w-lg overflow-hidden border border-gray-100"
            >
              <div className="bg-gradient-to-br from-blue-600 to-indigo-700 p-8 text-white text-center relative shrink-0">
                <div className="absolute top-4 right-4">
                  <button onClick={() => setShowSaveNamingModal(false)} className="text-white/60 hover:text-white">
                    <X className="w-6 h-6" />
                  </button>
                </div>
                <div className="bg-white/20 w-16 h-16 rounded-2xl flex items-center justify-center mx-auto mb-4 backdrop-blur-sm shadow-inner">
                  <Database className="w-8 h-8 text-white" />
                </div>
                <h3 className="text-2xl font-black mb-1 uppercase tracking-tight">Lưu đề thi vào Kho</h3>
                <p className="text-blue-100 text-sm opacity-90">Đặt tên dễ nhớ cho đề thi để dễ dàng tìm kiếm và tải về sau này.</p>
              </div>

              <div className="p-8 space-y-6">
                <div className="space-y-2">
                  <label className="text-xs font-black text-gray-400 uppercase tracking-widest block">Tên đề thi hiển thị</label>
                  <input 
                    type="text" 
                    value={customSaveTitle}
                    onChange={(e) => setCustomSaveTitle(e.target.value)}
                    placeholder="Ví dụ: Đề kiểm tra cuối kỳ I môn Tin học Lớp 3"
                    className="w-full p-4 rounded-xl border border-gray-200 outline-none focus:ring-2 focus:ring-blue-500 font-bold text-gray-800 text-sm bg-gray-50/50"
                  />
                </div>

                <div className="flex gap-3 pt-2">
                  <button 
                    onClick={() => setShowSaveNamingModal(false)}
                    className="flex-1 py-3.5 px-4 rounded-xl font-bold bg-gray-100 text-gray-500 hover:bg-gray-200 transition-colors text-sm"
                  >
                    Hủy bỏ
                  </button>
                  <button 
                    onClick={() => handleSaveExam(customSaveTitle)}
                    disabled={!customSaveTitle.trim() || saveExamLoading}
                    className="flex-1 py-3.5 px-4 rounded-xl font-bold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors text-sm flex items-center justify-center gap-2 disabled:opacity-50"
                  >
                    {saveExamLoading ? (
                      <span className="animate-spin rounded-full h-4 w-4 border-b-2 border-white"></span>
                    ) : (
                      <Save className="w-4 h-4" />
                    )}
                    Xác nhận lưu
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Feedback Modal */}
      <AnimatePresence>
        {showFeedbackModal && (
          <div className="fixed inset-0 z-[110] flex items-center justify-center p-4 bg-black/60 backdrop-blur-md">
            <motion.div 
              initial={{ opacity: 0, y: 50, scale: 0.9 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, scale: 0.9 }}
              className="bg-white rounded-[3rem] shadow-2xl w-full max-w-lg overflow-hidden max-h-[95vh] flex flex-col"
            >
              <div className="bg-gradient-to-br from-blue-600 to-indigo-700 p-8 text-white text-center relative shrink-0">
                <div className="absolute top-4 right-4">
                  <button onClick={confirmLogout} className="text-white/60 hover:text-white">
                    <X className="w-6 h-6" />
                  </button>
                </div>
                <div className="bg-white/20 w-16 h-16 rounded-2xl flex items-center justify-center mx-auto mb-4 backdrop-blur-sm">
                  <Heart className="w-8 h-8 text-white fill-white" />
                </div>
                <h3 className="text-2xl font-bold mb-1">Bạn cảm thấy thế nào?</h3>
                <p className="text-blue-100 text-sm">Ý kiến của bạn giúp chúng tôi cải thiện ứng dụng tốt hơn mỗi ngày.</p>
              </div>
              
              <div className="p-8 space-y-6 overflow-y-auto">
                <div className="flex flex-col items-center gap-3">
                  <p className="text-xs font-black text-gray-400 uppercase tracking-widest">Mức độ hài lòng</p>
                  <div className="flex gap-3">
                    {[1, 2, 3, 4, 5].map((star) => (
                      <button 
                        key={star}
                        onClick={() => setFeedbackRating(star)}
                        className="transition-transform hover:scale-125 focus:outline-none"
                      >
                        <Star 
                          className={cn(
                            "w-10 h-10 transition-colors",
                            star <= feedbackRating ? "fill-amber-400 text-amber-400" : "text-gray-200"
                          )} 
                        />
                      </button>
                    ))}
                  </div>
                  <p className="text-sm font-bold text-gray-700">
                    {feedbackRating === 1 && "Rất tệ 😞"}
                    {feedbackRating === 2 && "Tệ 😕"}
                    {feedbackRating === 3 && "Bình thường 😐"}
                    {feedbackRating === 4 && "Tốt 🙂"}
                    {feedbackRating === 5 && "Tuyệt vời! 😍"}
                  </p>
                </div>

                <div className="space-y-2">
                  <p className="text-xs font-black text-gray-400 uppercase tracking-widest">Lời nhắn của bạn</p>
                  <textarea 
                    value={feedbackComment}
                    onChange={(e) => setFeedbackComment(e.target.value)}
                    placeholder="Hãy chia sẻ trải nghiệm của bạn hoặc góp ý tính năng mới..."
                    className="w-full p-4 rounded-2xl border border-gray-100 bg-gray-50 outline-none focus:ring-2 focus:ring-blue-500 min-h-[100px] text-sm transition-all"
                  />
                </div>

                <div className="flex flex-col gap-3">
                  <button 
                    onClick={handleFeedbackSubmit}
                    className="w-full py-3 bg-blue-600 text-white rounded-xl font-bold text-xs shadow-md shadow-blue-100 hover:bg-blue-700 transition-all uppercase tracking-widest"
                  >
                    Gửi đánh giá & Thoát
                  </button>
                  <button 
                    onClick={confirmLogout}
                    className="w-full py-3 text-gray-400 font-bold text-sm hover:text-gray-600 transition-all"
                  >
                    Bỏ qua và thoát
                  </button>
                </div>

                <div className="mt-4 pt-4 border-t border-gray-100 text-center">
                  <p className="text-[11px] text-gray-400 leading-relaxed italic">
                    "Mọi trải nghiệm của quý Thầy Cô đều vô cùng quý giá với chúng tôi. Đừng ngần ngại để lại đánh giá hoặc góp ý để mình có cơ hội cải thiện ứng dụng tốt hơn nhé. Cảm ơn bạn đã tin tưởng và lựa chọn 'Trợ lý Tạo đề - ma trận'!"
                  </p>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

// --- Sub-components ---

const DashboardButton = ({ icon, title, desc, color, onClick }: { icon: React.ReactNode, title: string, desc: string, color: string, onClick: () => void }) => (
  <button 
    onClick={onClick}
    className="bg-white rounded-3xl p-8 shadow-xl hover:shadow-2xl transition-all group border border-gray-100 flex flex-col items-center text-center space-y-4 hover:-translate-y-2"
  >
    <div className={cn("w-20 h-20 rounded-2xl flex items-center justify-center text-white shadow-lg transition-transform group-hover:scale-110", color)}>
      {icon}
    </div>
    <div>
      <h3 className="text-xl font-bold text-gray-800">{title}</h3>
      <p className="text-gray-500 text-sm">{desc}</p>
    </div>
  </button>
);

const ExamCreationGuide = () => (
  <div className="w-full mt-6 bg-white rounded-3xl p-6 md:p-8 border border-gray-100 shadow-md">
    <h4 className="text-base font-black text-gray-900 mb-6 flex items-center gap-2.5 font-display">
      <div className="bg-blue-50 p-1.5 rounded-xl">
        <Layers className="w-4 h-4 text-blue-600" />
      </div>
      HƯỚNG DẪN CÁCH TẠO ĐỀ
    </h4>
    <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
      <div className="flex gap-3">
        <div className="w-8 h-8 rounded-lg bg-blue-50 text-blue-600 flex items-center justify-center text-xs font-black shrink-0 font-display">
          01
        </div>
        <div className="space-y-0.5">
          <h5 className="font-extrabold text-gray-900 text-xs font-display">Bước 1 (Thông tin chung)</h5>
          <p className="text-gray-500 text-[11px] leading-relaxed">
            Điền các thông tin chung như lớp học, môn học, Bộ sách, thời điểm kiểm tra, năm học, thời gian làm bài.
          </p>
        </div>
      </div>
      <div className="flex gap-3">
        <div className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center text-xs font-black shrink-0 font-display">
          02
        </div>
        <div className="space-y-0.5">
          <h5 className="font-extrabold text-gray-900 text-xs font-display">Bước 2 (Cấu trúc đề & Ma trận)</h5>
          <p className="text-gray-500 text-[11px] leading-relaxed">
            Lựa chọn chế độ tạo đề và cấu trúc ma trận phù hợp (thiết lập tỷ lệ nhận biết, thông hiểu, vận dụng).
          </p>
        </div>
      </div>
      <div className="flex gap-3">
        <div className="w-8 h-8 rounded-lg bg-amber-50 text-amber-600 flex items-center justify-center text-xs font-black shrink-0 font-display">
          03
        </div>
        <div className="space-y-0.5">
          <h5 className="font-extrabold text-gray-900 text-xs font-display">Bước 3 (Tài liệu tham khảo)</h5>
          <p className="text-gray-500 text-[11px] leading-relaxed">
            Tải tài liệu tham khảo để tạo đề (kế hoạch môn học, sách giáo khoa, hình ảnh tên các chủ đề, các bài học..).
          </p>
        </div>
      </div>
      <div className="flex gap-3">
        <div className="w-8 h-8 rounded-lg bg-red-50 text-red-600 flex items-center justify-center text-xs font-black shrink-0 font-display">
          04
        </div>
        <div className="space-y-0.5">
          <h5 className="font-extrabold text-gray-900 text-xs font-display">Bước 4 (Bắt đầu tạo đề)</h5>
          <p className="text-gray-500 text-[11px] leading-relaxed">
            Ấn vào nút BẮT ĐẦU TẠO ĐỀ NGAY để khởi chạy quá trình phân tích và tạo tự động đề thi từ hệ thống AI.
          </p>
        </div>
      </div>
    </div>
  </div>
);

const MatrixInput = ({ label, count, points, onCountChange, onPointsChange, disabled }: { 
  label: string, 
  count: number, 
  points: number, 
  onCountChange: (v: number) => void, 
  onPointsChange: (v: number) => void, 
  disabled?: boolean 
}) => {
  const pointOptions = [0.25, 0.5, 1, 1.5, 2];
  const showCustomOption = !pointOptions.includes(points);
  
  return (
    <div className="bg-white p-4 rounded-2xl border border-gray-100 shadow-sm space-y-3 group hover:border-blue-200 transition-colors">
      <div className="flex items-center justify-between">
        <label className="text-[10px] font-black text-gray-400 uppercase tracking-widest group-hover:text-blue-600 transition-colors font-display truncate">{label}</label>
        <div className="w-6 h-6 rounded-lg bg-blue-50 flex items-center justify-center">
          <Edit3 className="w-3 h-3 text-blue-400" />
        </div>
      </div>
      <div className="grid grid-cols-2 gap-3">
        <div className="space-y-1">
          <span className="text-[9px] text-gray-400 font-bold uppercase tracking-tighter block">Số câu</span>
          <input 
            type="number" 
            value={count}
            onChange={(e) => onCountChange(Number(e.target.value))}
            className="w-full p-2 rounded-xl border border-gray-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-blue-500 bg-gray-50/50 group-hover:bg-white transition-all disabled:opacity-50"
            disabled={disabled}
          />
        </div>
        <div className="space-y-1">
          <span className="text-[9px] text-gray-400 font-bold uppercase tracking-tighter block">Điểm/Câu</span>
          <select 
            value={points}
            onChange={(e) => onPointsChange(Number(e.target.value))}
            className="w-full p-2 rounded-xl border border-blue-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-blue-500 bg-blue-50/30 text-blue-700 group-hover:bg-white transition-all disabled:opacity-50"
            disabled={disabled}
          >
            {showCustomOption && <option value={points}>{points}đ</option>}
            <option value="0.25">0.25đ</option>
            <option value="0.5">0.5đ</option>
            <option value="1">1.0đ</option>
            <option value="1.5">1.5đ</option>
            <option value="2">2.0đ</option>
          </select>
        </div>
      </div>
    </div>
  );
};

const MatrixGroupInput = ({ label, count, points, onCountChange, onPointsChange, disabled }: { 
  label: string, 
  count: number, 
  points: number, 
  onCountChange: (v: number) => void, 
  onPointsChange: (v: number) => void, 
  disabled?: boolean 
}) => {
  const pointOptions = [0.25, 0.5, 1, 1.5, 2];
  const showCustomOption = !pointOptions.includes(points);

  return (
    <div className="bg-white p-4 rounded-2xl border border-gray-100 shadow-sm space-y-3 group hover:border-indigo-200 transition-colors">
      <div className="flex items-center justify-between">
        <label className="text-[10px] font-black text-gray-400 uppercase tracking-widest group-hover:text-indigo-600 transition-colors font-display">{label}</label>
        <div className="w-6 h-6 rounded-lg bg-indigo-50 flex items-center justify-center">
          <Edit3 className="w-3 h-3 text-indigo-400" />
        </div>
      </div>
      <div className="grid grid-cols-2 gap-3">
        <div className="space-y-1">
          <span className="text-[9px] text-gray-400 font-bold uppercase tracking-tighter block">Số câu</span>
          <input 
            type="number" 
            value={count}
            onChange={(e) => onCountChange(Number(e.target.value))}
            className="w-full p-2 rounded-xl border border-gray-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-indigo-500 bg-gray-50/50 group-hover:bg-white transition-all disabled:opacity-50"
            disabled={disabled}
          />
        </div>
        <div className="space-y-1">
          <span className="text-[9px] text-gray-400 font-bold uppercase tracking-tighter block">Điểm/Câu</span>
          <select 
            value={points}
            onChange={(e) => onPointsChange(Number(e.target.value))}
            className="w-full p-2 rounded-xl border border-indigo-100 outline-none text-sm font-black text-center focus:ring-2 focus:ring-indigo-500 bg-indigo-50/30 text-indigo-700 group-hover:bg-white transition-all disabled:opacity-50"
            disabled={disabled}
          >
            {showCustomOption && <option value={points}>{points}đ</option>}
            <option value="0.25">0.25đ</option>
            <option value="0.5">0.5đ</option>
            <option value="1">1.0đ</option>
            <option value="1.5">1.5đ</option>
            <option value="2">2.0đ</option>
          </select>
        </div>
      </div>
    </div>
  );
};
