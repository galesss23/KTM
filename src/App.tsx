import React, { useState, useEffect, useRef } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import * as htmlToImage from 'html-to-image';
import { jsPDF } from 'jspdf';
import * as XLSX from 'xlsx';
import { 
  User, 
  Settings as SettingsIcon, 
  Plus, 
  Trash2, 
  Upload, 
  IdCard, 
  MapPin, 
  GraduationCap,
  Download,
  CheckCircle2,
  AlertCircle,
  Loader2
} from 'lucide-react';
import { QRCodeSVG } from 'qrcode.react';
import { Settings, Prodi, StudentData } from './types';

export default function App() {
  const [view, setView] = useState<'student' | 'admin'>('student');
  const [settings, setSettings] = useState<Settings>({
    logo_url: '',
    header_text: '',
    university_name: '',
    campus_address: '',
    campus_slogan: '',
    bg_image_url: ''
  });
  const [prodis, setProdis] = useState<Prodi[]>([]);
  const [studentData, setStudentData] = useState<StudentData>({
    name: '',
    nim: '',
    prodi: '',
    address: '',
    photo: ''
  });
  const [loading, setLoading] = useState(true);
  const [downloading, setDownloading] = useState(false);
  const [downloadingPNG, setDownloadingPNG] = useState(false);
  const [newProdi, setNewProdi] = useState('');
  const [saveStatus, setSaveStatus] = useState<'idle' | 'saving' | 'success' | 'error'>('idle');
  const [excelStudents, setExcelStudents] = useState<StudentData[]>([]);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const adminLogoInputRef = useRef<HTMLInputElement>(null);
  const adminBgInputRef = useRef<HTMLInputElement>(null);
  const cardRef = useRef<HTMLDivElement>(null);
  const backCardRef = useRef<HTMLDivElement>(null);
  const hiddenCardRef = useRef<HTMLDivElement>(null);
  const hiddenBackCardRef = useRef<HTMLDivElement>(null);
  const excelInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    fetchData();
  }, []);

  const fetchData = async () => {
    setLoading(true);
    try {
      const [settingsRes, prodiRes] = await Promise.all([
        fetch('/api/settings'),
        fetch('/api/prodi')
      ]);
      const settingsData = await settingsRes.json();
      const prodiData = await prodiRes.json();
      setSettings(settingsData);
      setProdis(prodiData);
      if (prodiData.length > 0) {
        setStudentData(prev => ({ ...prev, prodi: prodiData[0].name }));
      }
    } catch (error) {
      console.error('Error fetching data:', error);
    } finally {
      setLoading(false);
    }
  };

  const handleSaveSettings = async () => {
    setSaveStatus('saving');
    try {
      const res = await fetch('/api/settings', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(settings)
      });
      if (res.ok) {
        setSaveStatus('success');
        setTimeout(() => setSaveStatus('idle'), 2000);
      } else {
        setSaveStatus('error');
      }
    } catch (error) {
      setSaveStatus('error');
    }
  };

  const handleAddProdi = async () => {
    if (!newProdi.trim()) return;
    try {
      await fetch('/api/prodi', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: newProdi })
      });
      setNewProdi('');
      fetchData();
    } catch (error) {
      console.error('Error adding prodi:', error);
    }
  };

  const handleDeleteProdi = async (id: number) => {
    try {
      await fetch(`/api/prodi/${id}`, { method: 'DELETE' });
      fetchData();
    } catch (error) {
      console.error('Error deleting prodi:', error);
    }
  };

  const handlePhotoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        setStudentData(prev => ({ ...prev, photo: reader.result as string }));
      };
      reader.readAsDataURL(file);
    }
  };

  const handleAdminLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        setSettings(prev => ({ ...prev, logo_url: reader.result as string }));
      };
      reader.readAsDataURL(file);
    }
  };

  const handleAdminBgUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        setSettings(prev => ({ ...prev, bg_image_url: reader.result as string }));
      };
      reader.readAsDataURL(file);
    }
  };

  const handleDownloadExcelTemplate = () => {
    const templateData = [
      {
        Nama: 'John Doe',
        NIM: '1234567890',
        Prodi: 'Teknik Informatika',
        Alamat: 'Jl. Contoh Alamat No. 123, Kota'
      }
    ];
    const ws = XLSX.utils.json_to_sheet(templateData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Template');
    XLSX.writeFile(wb, 'Template_Data_Mahasiswa.xlsx');
  };

  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws);
        
        const mappedStudents: StudentData[] = data.map((row: any) => ({
          name: row.Nama || row.name || row.Name || '',
          nim: row.NIM || row.nim || row.Nim || '',
          prodi: row.Prodi || row.prodi || row['Program Studi'] || '',
          address: row.Alamat || row.alamat || row.Address || '',
          photo: ''
        }));

        if (mappedStudents.length > 0) {
          setExcelStudents(mappedStudents);
          setStudentData(prev => ({ ...prev, ...mappedStudents[0] }));
        }
      } catch (err) {
        console.error(err);
        alert('Gagal membaca file Excel. Pastikan formatnya benar.');
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleDownloadPDF = async () => {
    if (!hiddenCardRef.current || !hiddenBackCardRef.current) return;
    setDownloading(true);
    try {
      const frontUrl = await htmlToImage.toPng(hiddenCardRef.current, {
        width: 400,
        height: 252,
        pixelRatio: 3,
        cacheBust: true,
      });

      const backUrl = await htmlToImage.toPng(hiddenBackCardRef.current, {
        width: 400,
        height: 252,
        pixelRatio: 3,
        cacheBust: true,
      });
      
      const pdf = new jsPDF({
        orientation: 'landscape',
        unit: 'px',
        format: [400, 252]
      });
      
      // Page 1: Front
      pdf.addImage(frontUrl, 'PNG', 0, 0, 400, 252);
      
      // Page 2: Back
      pdf.addPage([400, 252], 'landscape');
      pdf.addImage(backUrl, 'PNG', 0, 0, 400, 252);
      
      pdf.save(`KTM_${studentData.nim || 'Mahasiswa'}.pdf`);
    } catch (error) {
      console.error('Error generating PDF:', error);
      alert('Gagal mengunduh PDF. Silakan coba lagi.');
    } finally {
      setDownloading(false);
    }
  };

  const handleDownloadPNG = async () => {
    if (!hiddenCardRef.current || !hiddenBackCardRef.current) return;
    setDownloadingPNG(true);
    try {
      const frontUrl = await htmlToImage.toPng(hiddenCardRef.current, {
        width: 400,
        height: 252,
        pixelRatio: 3,
        cacheBust: true,
      });

      const backUrl = await htmlToImage.toPng(hiddenBackCardRef.current, {
        width: 400,
        height: 252,
        pixelRatio: 3,
        cacheBust: true,
      });
      
      // Download Front
      const linkFront = document.createElement('a');
      linkFront.download = `KTM_Depan_${studentData.nim || 'Mahasiswa'}.png`;
      linkFront.href = frontUrl;
      linkFront.click();

      // Small delay for browser to handle multiple downloads
      setTimeout(() => {
        const linkBack = document.createElement('a');
        linkBack.download = `KTM_Belakang_${studentData.nim || 'Mahasiswa'}.png`;
        linkBack.href = backUrl;
        linkBack.click();
      }, 500);

    } catch (error) {
      console.error('Error generating PNG:', error);
      alert('Gagal mengunduh PNG. Silakan coba lagi.');
    } finally {
      setDownloadingPNG(false);
    }
  };

  if (loading) {
    return (
      <div className="min-h-screen bg-stone-50 flex items-center justify-center">
        <div className="animate-pulse flex flex-col items-center gap-4">
          <div className="w-12 h-12 bg-emerald-200 rounded-full"></div>
          <p className="text-stone-500 font-medium">Memuat data...</p>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-stone-50 text-stone-900 font-sans">
      {/* Navigation */}
      <nav className="bg-white border-b border-stone-200 sticky top-0 z-50">
        <div className="max-w-5xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-emerald-600 p-2 rounded-lg">
              <IdCard className="text-white w-6 h-6" />
            </div>
            <h1 className="font-bold text-xl tracking-tight hidden sm:block">KTM Generator</h1>
          </div>
          <div className="flex bg-stone-100 p-1 rounded-xl">
            <button 
              onClick={() => setView('student')}
              className={`px-4 py-2 rounded-lg text-sm font-medium transition-all flex items-center gap-2 ${view === 'student' ? 'bg-white shadow-sm text-emerald-700' : 'text-stone-500 hover:text-stone-700'}`}
            >
              <User size={16} />
              Mahasiswa
            </button>
            <button 
              onClick={() => setView('admin')}
              className={`px-4 py-2 rounded-lg text-sm font-medium transition-all flex items-center gap-2 ${view === 'admin' ? 'bg-white shadow-sm text-emerald-700' : 'text-stone-500 hover:text-stone-700'}`}
            >
              <SettingsIcon size={16} />
              Admin
            </button>
          </div>
        </div>
      </nav>

      <main className="max-w-5xl mx-auto p-4 md:p-8">
        <AnimatePresence mode="wait">
          {view === 'student' ? (
            <motion.div 
              key="student"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="grid grid-cols-1 lg:grid-cols-2 gap-8"
            >
              {/* Form Section */}
              <div className="space-y-6 no-print">
                <div className="bg-white p-6 rounded-2xl shadow-sm border border-stone-200">
                  <div className="flex items-center justify-between mb-6">
                    <h2 className="text-lg font-semibold flex items-center gap-2">
                      <User className="text-emerald-600" size={20} />
                      Data Mahasiswa
                    </h2>
                    <div className="flex items-center gap-2">
                      <button 
                        onClick={handleDownloadExcelTemplate}
                        className="px-3 py-1.5 text-xs font-medium text-emerald-700 bg-emerald-50 rounded-lg hover:bg-emerald-100 border border-emerald-200 transition flex items-center gap-1 cursor-pointer"
                        title="Download Template Excel"
                      >
                        <Download size={14} />
                        Template
                      </button>
                      <button 
                        onClick={() => excelInputRef.current?.click()}
                        className="px-3 py-1.5 text-xs font-medium text-white bg-emerald-600 rounded-lg hover:bg-emerald-700 transition flex items-center gap-1 cursor-pointer"
                      >
                        <Upload size={14} />
                        Upload Excel
                      </button>
                      <input 
                        type="file" 
                        ref={excelInputRef} 
                        className="hidden" 
                        accept=".xlsx, .xls, .csv" 
                        onChange={handleExcelUpload} 
                      />
                    </div>
                  </div>
                  
                  {excelStudents.length > 0 && (
                    <div className="mb-6 p-4 bg-emerald-50 border border-emerald-100 rounded-xl">
                      <label className="block text-xs font-bold text-emerald-700 uppercase tracking-wider mb-2">Pilih Data dari Excel ({excelStudents.length} Mahasiswa)</label>
                      <select 
                        onChange={e => {
                          const idx = parseInt(e.target.value);
                          if (!isNaN(idx) && excelStudents[idx]) {
                            setStudentData(prev => ({ ...prev, ...excelStudents[idx] }));
                          }
                        }}
                        className="w-full px-4 py-2.5 bg-white border border-emerald-200 rounded-lg focus:ring-2 focus:ring-emerald-500 outline-none"
                      >
                        {excelStudents.map((s, idx) => (
                          <option key={idx} value={idx}>{s.name} - {s.nim}</option>
                        ))}
                      </select>
                    </div>
                  )}

                  <div className="space-y-4">
                    <div>
                      <label className="block text-xs font-bold text-stone-500 uppercase tracking-wider mb-1">Nama Lengkap (Maks 100 karakter)</label>
                      <input 
                        type="text" 
                        maxLength={100}
                        value={studentData.name}
                        onChange={e => setStudentData(prev => ({ ...prev, name: e.target.value }))}
                        className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 focus:border-transparent transition-all outline-none"
                        placeholder="Contoh: Ahmad Fauzi"
                      />
                    </div>
                    
                    <div className="grid grid-cols-2 gap-4">
                      <div>
                        <label className="block text-xs font-bold text-stone-500 uppercase tracking-wider mb-1">NIM</label>
                        <input 
                          type="text" 
                          value={studentData.nim}
                          onChange={e => setStudentData(prev => ({ ...prev, nim: e.target.value }))}
                          className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 focus:border-transparent transition-all outline-none"
                          placeholder="202301001"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-stone-500 uppercase tracking-wider mb-1">Program Studi</label>
                        <select 
                          value={studentData.prodi}
                          onChange={e => setStudentData(prev => ({ ...prev, prodi: e.target.value }))}
                          className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 focus:border-transparent transition-all outline-none"
                        >
                          {prodis.map(p => (
                            <option key={p.id} value={p.name}>{p.name}</option>
                          ))}
                        </select>
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-stone-500 uppercase tracking-wider mb-1">Alamat</label>
                      <textarea 
                        value={studentData.address}
                        onChange={e => setStudentData(prev => ({ ...prev, address: e.target.value }))}
                        className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 focus:border-transparent transition-all outline-none resize-none h-24"
                        placeholder="Jl. Merdeka No. 123, Cilacap"
                      />
                    </div>

                    <div>
                      <label className="block text-xs font-bold text-stone-500 uppercase tracking-wider mb-1">Foto Profil</label>
                      <div 
                        onClick={() => fileInputRef.current?.click()}
                        className="mt-1 flex justify-center px-6 pt-5 pb-6 border-2 border-stone-200 border-dashed rounded-2xl cursor-pointer hover:border-emerald-400 hover:bg-emerald-50/30 transition-all group"
                      >
                        <div className="space-y-1 text-center">
                          {studentData.photo ? (
                            <img src={studentData.photo} alt="Preview" className="mx-auto h-24 w-24 object-cover rounded-lg shadow-md" />
                          ) : (
                            <Upload className="mx-auto h-12 w-12 text-stone-400 group-hover:text-emerald-500 transition-colors" />
                          )}
                          <div className="flex text-sm text-stone-600">
                            <span className="relative cursor-pointer font-medium text-emerald-600 hover:text-emerald-500">
                              {studentData.photo ? 'Ganti Foto' : 'Upload Foto'}
                            </span>
                          </div>
                          <p className="text-xs text-stone-500">PNG, JPG up to 2MB</p>
                        </div>
                        <input type="file" ref={fileInputRef} className="hidden" accept="image/*" onChange={handlePhotoUpload} />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              {/* Preview Section */}
              <div className="space-y-6">
                <div className="lg:sticky lg:top-24">
                  <h2 className="text-lg font-semibold mb-6 flex items-center gap-2">
                    <IdCard className="text-slate-900" size={20} />
                    Preview KTM
                  </h2>
                  
                  <div className="flex flex-col gap-8">
                    <div>
                      <h3 className="text-xs font-bold text-stone-400 uppercase tracking-widest mb-3 text-center">Tampak Depan</h3>
                      {/* The KTM Card - Modern Navy/Orange Redesign */}
                      <div ref={cardRef} className="printable-card" style={{ position: 'relative', width: '100%', maxWidth: '400px', margin: '0 auto', aspectRatio: '1.586/1', overflow: 'hidden', backgroundColor: '#f8fafc', borderRadius: '16px', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)', border: '1px solid #e2e8f0' }}>
                        {/* Background Image Layer */}
                        {settings.bg_image_url && (
                          <div style={{ position: 'absolute', inset: 0, backgroundImage: `url(${settings.bg_image_url})`, backgroundSize: 'cover', backgroundPosition: 'center', opacity: 0.15, zIndex: 0 }}></div>
                        )}
                        
                        {/* White Grid Overlay */}
                        <div style={{ position: 'absolute', inset: 0, backgroundImage: 'linear-gradient(to right, #ffffff 1px, transparent 1px), linear-gradient(to bottom, #ffffff 1px, transparent 1px)', backgroundSize: '20px 20px', zIndex: 0 }}></div>

                        {/* Navy Side Bar / Header */}
                        <div style={{ position: 'absolute', top: 0, left: 0, width: '100%', height: '35%', zIndex: 1, backgroundColor: '#0f172a' }}>
                          {/* Orange Accent Line */}
                          <div style={{ position: 'absolute', bottom: 0, left: 0, width: '100%', height: '4px', backgroundColor: '#f97316' }}></div>
                          {/* Decorative Pattern */}
                          <div style={{ position: 'absolute', inset: 0, opacity: 0.1, backgroundImage: 'linear-gradient(45deg, #ffffff 25%, transparent 25%, transparent 50%, #ffffff 50%, #ffffff 75%, transparent 75%, transparent)', backgroundSize: '20px 20px' }}></div>
                        </div>

                        {/* Content Layer */}
                        <div style={{ position: 'relative', zIndex: 10, height: '100%', display: 'flex', flexDirection: 'column' }}>
                          {/* Header */}
                          <div style={{ padding: '12px', display: 'flex', alignItems: 'center', gap: '12px' }}>
                            <div style={{ flexShrink: 0, backgroundColor: '#ffffff', padding: '6px', borderRadius: '12px', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}>
                              <img src={settings.logo_url} alt="Logo" style={{ height: '48px', width: '48px', objectFit: 'contain' }} />
                            </div>
                            <div style={{ flex: 1, minWidth: 0 }}>
                              <h3 style={{ fontSize: '12px', fontWeight: 'bold', lineHeight: '1.2', textTransform: 'uppercase', letterSpacing: '0.1em', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', color: '#fb923c', margin: 0 }}>{settings.university_name}</h3>
                              <h4 style={{ fontSize: '16px', fontWeight: '900', lineHeight: '1.1', textTransform: 'uppercase', letterSpacing: '-0.05em', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', color: '#ffffff', margin: '2px 0 0 0' }}>{settings.header_text}</h4>
                              <p style={{ fontSize: '7px', lineHeight: '1.2', marginTop: '2px', fontStyle: 'italic', color: 'rgba(255, 255, 255, 0.6)', margin: 0, display: '-webkit-box', WebkitLineClamp: 1, WebkitBoxOrient: 'vertical', overflow: 'hidden' }}>{settings.campus_address}</p>
                            </div>
                          </div>

                          {/* Main Body */}
                          <div style={{ flex: 1, padding: '4px 20px', display: 'flex', gap: '24px', alignItems: 'center', minHeight: 0 }}>
                            {/* Photo Container */}
                            <div style={{ position: 'relative', flexShrink: 0 }}>
                              <div style={{ width: '96px', aspectRatio: '3/4', borderRadius: '8px', overflow: 'hidden', backgroundColor: '#f8fafc', border: '3px solid #ffffff', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}>
                                {studentData.photo ? (
                                  <img src={studentData.photo} alt="Student" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                                ) : (
                                  <div style={{ width: '100%', height: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#f1f5f9' }}>
                                    <User style={{ width: '40px', height: '40px', color: '#cbd5e1' }} />
                                  </div>
                                )}
                              </div>
                              {/* Orange Badge */}
                              <div style={{ position: 'absolute', bottom: '-4px', right: '-4px', fontSize: '7px', fontWeight: 'bold', padding: '2px 6px', borderRadius: '4px', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.1)', textTransform: 'uppercase', letterSpacing: '-0.02em', backgroundColor: '#f97316', color: '#ffffff' }}>
                                Active
                              </div>
                            </div>

                            {/* Info */}
                            <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: '12px', minWidth: 0 }}>
                              <div style={{ margin: 0 }}>
                                <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>Nama Lengkap</p>
                                <p style={{ 
                                  fontSize: studentData.name.length > 60 ? '9px' : studentData.name.length > 30 ? '11px' : '13px', 
                                  lineHeight: '1.2',
                                  fontWeight: '800', 
                                  letterSpacing: '-0.02em', 
                                  display: '-webkit-box',
                                  WebkitLineClamp: 3,
                                  WebkitBoxOrient: 'vertical',
                                  overflow: 'hidden',
                                  textTransform: 'uppercase', 
                                  color: '#0f172a', 
                                  margin: 0 
                                }}>{studentData.name || 'FULL NAME'}</p>
                              </div>
                              
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '8px' }}>
                                <div style={{ margin: 0 }}>
                                  <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>NIM / Student ID</p>
                                  <p style={{ fontSize: '12px', fontFamily: 'monospace', fontWeight: '900', color: '#0f172a', margin: 0 }}>{studentData.nim || '000000000'}</p>
                                </div>
                                <div style={{ margin: 0 }}>
                                  <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>Program Studi</p>
                                  <p style={{ fontSize: '10px', fontWeight: 'bold', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', textTransform: 'uppercase', color: '#ea580c', margin: 0 }}>{studentData.prodi || 'STUDY PROGRAM'}</p>
                                </div>
                              </div>
                            </div>

                            {/* QR Code Container */}
                            <div style={{ flexShrink: 0, padding: '4px', backgroundColor: '#ffffff', borderRadius: '6px', border: '1px solid #f1f5f9', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)' }}>
                              <QRCodeSVG 
                                value={`STUDENT_ID:${studentData.nim || '00000000'}`} 
                                size={45}
                                level="H"
                                includeMargin={false}
                              />
                            </div>
                          </div>

                          {/* Footer */}
                          <div style={{ padding: '8px 20px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexShrink: 0, backgroundColor: '#f8fafc', borderTop: '1px solid #f1f5f9' }}>
                            <span style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', fontStyle: 'italic', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', maxWidth: '80%', color: '#94a3b8' }}>{settings.campus_slogan}</span>
                            <div style={{ display: 'flex', gap: '4px' }}>
                              <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#0f172a' }}></div>
                              <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#f97316' }}></div>
                              <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#cbd5e1' }}></div>
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>

                    <div>
                      <h3 className="text-xs font-bold text-stone-400 uppercase tracking-widest mb-3 text-center">Tampak Belakang</h3>
                      {/* KTM Back Side */}
                      <div ref={backCardRef} className="printable-card" style={{ position: 'relative', width: '100%', maxWidth: '400px', margin: '0 auto', aspectRatio: '1.586/1', overflow: 'hidden', backgroundColor: '#f8fafc', borderRadius: '16px', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)', border: '1px solid #e2e8f0' }}>
                        {/* Background Image Layer */}
                        {settings.bg_image_url && (
                          <div style={{ position: 'absolute', inset: 0, backgroundImage: `url(${settings.bg_image_url})`, backgroundSize: 'cover', backgroundPosition: 'center', opacity: 0.15, zIndex: 0 }}></div>
                        )}
                        
                        {/* White Grid Overlay */}
                        <div style={{ position: 'absolute', inset: 0, backgroundImage: 'linear-gradient(to right, #ffffff 1px, transparent 1px), linear-gradient(to bottom, #ffffff 1px, transparent 1px)', backgroundSize: '20px 20px', zIndex: 0 }}></div>

                        {/* Magnetic Stripe Simulation */}
                        <div style={{ position: 'absolute', top: '20px', left: 0, width: '100%', height: '40px', backgroundColor: '#1e293b', zIndex: 1 }}></div>

                        {/* Content Layer */}
                        <div style={{ position: 'relative', zIndex: 10, height: '100%', display: 'flex', flexDirection: 'column', paddingTop: '70px', paddingLeft: '20px', paddingRight: '20px' }}>
                          <div style={{ flex: 1 }}>
                            <h5 style={{ fontSize: '9px', fontWeight: 'bold', color: '#0f172a', marginBottom: '8px', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Ketentuan Penggunaan:</h5>
                            <ul style={{ padding: 0, margin: 0, listStyle: 'none' }}>
                              {[
                                "Kartu ini adalah milik Universitas Komputama.",
                                "Kartu ini tidak dapat dipindahtangankan kepada orang lain.",
                                "Apabila kartu ini hilang, harap segera melapor ke bagian administrasi.",
                                "Kartu ini wajib dibawa selama berada di lingkungan kampus.",
                                "Penyalahgunaan kartu ini akan dikenakan sanksi sesuai peraturan."
                              ].map((term, idx) => (
                                <li key={idx} style={{ fontSize: '7px', color: '#64748b', marginBottom: '3px', display: 'flex', gap: '4px' }}>
                                  <span>{idx + 1}.</span>
                                  <span>{term}</span>
                                </li>
                              ))}
                            </ul>
                          </div>

                          {/* Signature Area replaced with QR Codes */}
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', marginBottom: '15px' }}>
                            <div style={{ textAlign: 'center' }}>
                              <div style={{ padding: '2px', backgroundColor: '#ffffff', borderRadius: '4px', border: '1px solid #f1f5f9', marginBottom: '4px', display: 'inline-block' }}>
                                <QRCodeSVG 
                                  value={`SIGN_STUDENT:${studentData.nim || '00000000'}`} 
                                  size={35}
                                  level="M"
                                />
                              </div>
                              <p style={{ fontSize: '7px', color: '#94a3b8', textAlign: 'center', margin: 0 }}>Tanda Tangan Mahasiswa</p>
                            </div>
                            <div style={{ textAlign: 'center' }}>
                              <p style={{ fontSize: '7px', color: '#0f172a', fontWeight: 'bold', margin: '0 0 4px 0' }}>{settings.university_name}</p>
                              <div style={{ padding: '2px', backgroundColor: '#ffffff', borderRadius: '4px', border: '1px solid #f1f5f9', marginBottom: '4px', display: 'inline-block' }}>
                                <QRCodeSVG 
                                  value={`SIGN_REKTOR:${settings.university_name}`} 
                                  size={35}
                                  level="M"
                                />
                              </div>
                              <p style={{ fontSize: '7px', color: '#0f172a', fontWeight: 'bold', margin: 0 }}>Rektor</p>
                            </div>
                          </div>

                          {/* Footer Info */}
                          <div style={{ borderTop: '1px solid #f1f5f9', paddingTop: '8px', paddingBottom: '8px', display: 'flex', justifyContent: 'center' }}>
                            <p style={{ fontSize: '6px', color: '#94a3b8', margin: 0, textAlign: 'center' }}>{settings.campus_address}</p>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>

                  <div className="mt-8 flex flex-col items-center gap-4 no-print">
                    <div className="flex flex-wrap justify-center gap-3">
                      <button 
                        onClick={handleDownloadPDF}
                        disabled={downloading || downloadingPNG}
                        className="flex items-center gap-2 bg-slate-900 text-white px-6 py-3 rounded-2xl font-bold hover:bg-slate-800 transition-all shadow-lg shadow-slate-200 active:scale-95 disabled:opacity-50"
                      >
                        {downloading ? (
                          <Loader2 size={18} className="animate-spin text-orange-500" />
                        ) : (
                          <Download size={18} className="text-orange-500" />
                        )}
                        {downloading ? 'Mengunduh PDF...' : 'Download PDF'}
                      </button>

                      <button 
                        onClick={handleDownloadPNG}
                        disabled={downloading || downloadingPNG}
                        className="flex items-center gap-2 bg-white text-slate-900 border-2 border-slate-900 px-6 py-3 rounded-2xl font-bold hover:bg-slate-50 transition-all shadow-lg shadow-slate-100 active:scale-95 disabled:opacity-50"
                      >
                        {downloadingPNG ? (
                          <Loader2 size={18} className="animate-spin text-orange-500" />
                        ) : (
                          <Upload size={18} className="text-orange-500 rotate-180" />
                        )}
                        {downloadingPNG ? 'Mengunduh PNG...' : 'Download PNG'}
                      </button>
                    </div>
                    <p className="text-[10px] text-stone-400 flex items-center gap-1 italic">
                      <AlertCircle size={12} />
                      Tips: Pilih format PDF untuk dokumen resmi atau PNG untuk gambar.
                    </p>
                  </div>
                </div>
              </div>
            </motion.div>
          ) : (
            <motion.div 
              key="admin"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="max-w-2xl mx-auto space-y-8 no-print"
            >
              <div className="bg-white p-8 rounded-2xl shadow-sm border border-stone-200">
                <div className="flex items-center justify-between mb-8">
                  <h2 className="text-xl font-bold flex items-center gap-2">
                    <SettingsIcon className="text-emerald-600" size={24} />
                    Pengaturan KTM
                  </h2>
                  <div className="flex items-center gap-2">
                    {saveStatus === 'saving' && <span className="text-xs text-stone-400 animate-pulse">Menyimpan...</span>}
                    {saveStatus === 'success' && <span className="text-xs text-emerald-500 flex items-center gap-1"><CheckCircle2 size={14} /> Berhasil</span>}
                    {saveStatus === 'error' && <span className="text-xs text-red-500 flex items-center gap-1"><AlertCircle size={14} /> Gagal</span>}
                  </div>
                </div>

                <div className="space-y-6">
                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Logo Universitas</label>
                    <div className="flex gap-4 items-center">
                      <div 
                        onClick={() => adminLogoInputRef.current?.click()}
                        className="w-20 h-20 bg-stone-100 rounded-xl border-2 border-dashed border-stone-200 flex items-center justify-center p-2 cursor-pointer hover:border-emerald-400 hover:bg-emerald-50 transition-all group"
                      >
                        {settings.logo_url ? (
                          <img src={settings.logo_url} alt="Logo" className="max-w-full max-h-full object-contain" />
                        ) : (
                          <Upload className="text-stone-400 group-hover:text-emerald-500" size={20} />
                        )}
                      </div>
                      <div className="flex-1 space-y-2">
                        <input 
                          type="text" 
                          value={settings.logo_url}
                          onChange={e => setSettings(prev => ({ ...prev, logo_url: e.target.value }))}
                          className="w-full px-4 py-2 bg-stone-50 border border-stone-200 rounded-xl text-xs focus:ring-2 focus:ring-emerald-500 outline-none"
                          placeholder="Atau masukkan URL Logo..."
                        />
                        <button 
                          onClick={() => adminLogoInputRef.current?.click()}
                          className="text-xs font-medium text-emerald-600 hover:text-emerald-500"
                        >
                          Upload dari komputer
                        </button>
                        <input type="file" ref={adminLogoInputRef} className="hidden" accept="image/*" onChange={handleAdminLogoUpload} />
                      </div>
                    </div>
                  </div>

                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Nama Universitas</label>
                    <input 
                      type="text" 
                      value={settings.university_name}
                      onChange={e => setSettings(prev => ({ ...prev, university_name: e.target.value }))}
                      className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Header KTM</label>
                    <input 
                      type="text" 
                      value={settings.header_text}
                      onChange={e => setSettings(prev => ({ ...prev, header_text: e.target.value }))}
                      className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Alamat Kampus (Akan muncul di header)</label>
                    <input 
                      type="text" 
                      value={settings.campus_address}
                      onChange={e => setSettings(prev => ({ ...prev, campus_address: e.target.value }))}
                      className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none"
                      placeholder="Contoh: Jl. Raya Cilacap No. 123"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Slogan Kampus</label>
                    <input 
                      type="text" 
                      value={settings.campus_slogan}
                      onChange={e => setSettings(prev => ({ ...prev, campus_slogan: e.target.value }))}
                      className="w-full px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none"
                      placeholder="Contoh: Smart Campus for Future Leaders"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-semibold text-stone-700 mb-2">Foto Background KTM</label>
                    <div className="flex gap-4 items-center">
                      <div 
                        onClick={() => adminBgInputRef.current?.click()}
                        className="w-20 h-20 bg-stone-100 rounded-xl border-2 border-dashed border-stone-200 flex items-center justify-center p-2 cursor-pointer hover:border-emerald-400 hover:bg-emerald-50 transition-all group overflow-hidden"
                      >
                        {settings.bg_image_url ? (
                          <img src={settings.bg_image_url} alt="Background" className="w-full h-full object-cover rounded-lg" />
                        ) : (
                          <Upload className="text-stone-400 group-hover:text-emerald-500" size={20} />
                        )}
                      </div>
                      <div className="flex-1 space-y-2">
                        <input 
                          type="text" 
                          value={settings.bg_image_url}
                          onChange={e => setSettings(prev => ({ ...prev, bg_image_url: e.target.value }))}
                          className="w-full px-4 py-2 bg-stone-50 border border-stone-200 rounded-xl text-xs focus:ring-2 focus:ring-emerald-500 outline-none"
                          placeholder="Atau masukkan URL Background..."
                        />
                        <button 
                          onClick={() => adminBgInputRef.current?.click()}
                          className="text-xs font-medium text-emerald-600 hover:text-emerald-500"
                        >
                          Upload Background
                        </button>
                        <input type="file" ref={adminBgInputRef} className="hidden" accept="image/*" onChange={handleAdminBgUpload} />
                      </div>
                    </div>
                  </div>

                  <button 
                    onClick={handleSaveSettings}
                    disabled={saveStatus === 'saving'}
                    className="w-full bg-stone-900 text-white py-3 rounded-xl font-bold hover:bg-stone-800 transition-all active:scale-95 disabled:opacity-50"
                  >
                    Simpan Perubahan
                  </button>
                </div>
              </div>

              <div className="bg-white p-8 rounded-2xl shadow-sm border border-stone-200">
                <h2 className="text-xl font-bold mb-6 flex items-center gap-2">
                  <GraduationCap className="text-emerald-600" size={24} />
                  Program Studi
                </h2>

                <div className="flex gap-2 mb-6">
                  <input 
                    type="text" 
                    value={newProdi}
                    onChange={e => setNewProdi(e.target.value)}
                    className="flex-1 px-4 py-2.5 bg-stone-50 border border-stone-200 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none"
                    placeholder="Tambah Program Studi baru..."
                  />
                  <button 
                    onClick={handleAddProdi}
                    className="bg-emerald-600 text-white p-2.5 rounded-xl hover:bg-emerald-700 transition-all"
                  >
                    <Plus size={24} />
                  </button>
                </div>

                <div className="space-y-2">
                  {prodis.map(p => (
                    <div key={p.id} className="flex items-center justify-between p-4 bg-stone-50 rounded-xl border border-stone-100 hover:border-stone-200 transition-all group">
                      <span className="font-medium text-stone-700">{p.name}</span>
                      <button 
                        onClick={() => handleDeleteProdi(p.id)}
                        className="text-stone-400 hover:text-red-500 p-1 transition-colors opacity-0 group-hover:opacity-100"
                      >
                        <Trash2 size={18} />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      <footer className="max-w-5xl mx-auto p-8 text-center text-stone-400 text-sm">
        <p>&copy; 2026 Universitas Komputama. All rights reserved.</p>
      </footer>

      {/* Hidden KTM Card for High-Quality Capture (Fixed 400x252) */}
      <div style={{ position: 'absolute', left: '-9999px', top: '-9999px', pointerEvents: 'none' }}>
        {/* Front Side */}
        <div ref={hiddenCardRef} style={{ width: '400px', height: '252px', backgroundColor: '#f8fafc', borderRadius: '16px', overflow: 'hidden', border: '1px solid #e2e8f0', position: 'relative' }}>
          {/* Background Image Layer */}
          {settings.bg_image_url && (
            <div style={{ position: 'absolute', inset: 0, backgroundImage: `url(${settings.bg_image_url})`, backgroundSize: 'cover', backgroundPosition: 'center', opacity: 0.15, zIndex: 0 }}></div>
          )}
          
          {/* White Grid Overlay */}
          <div style={{ position: 'absolute', inset: 0, backgroundImage: 'linear-gradient(to right, #ffffff 1px, transparent 1px), linear-gradient(to bottom, #ffffff 1px, transparent 1px)', backgroundSize: '20px 20px', zIndex: 0 }}></div>

          {/* Navy Side Bar / Header */}
          <div style={{ position: 'absolute', top: 0, left: 0, width: '100%', height: '35%', zIndex: 1, backgroundColor: '#0f172a' }}>
            <div style={{ position: 'absolute', bottom: 0, left: 0, width: '100%', height: '4px', backgroundColor: '#f97316' }}></div>
            <div style={{ position: 'absolute', inset: 0, opacity: 0.1, backgroundImage: 'linear-gradient(45deg, #ffffff 25%, transparent 25%, transparent 50%, #ffffff 50%, #ffffff 75%, transparent 75%, transparent)', backgroundSize: '20px 20px' }}></div>
          </div>

          {/* Content Layer */}
          <div style={{ position: 'relative', zIndex: 10, height: '100%', display: 'flex', flexDirection: 'column' }}>
            {/* Header */}
            <div style={{ padding: '12px', display: 'flex', alignItems: 'center', gap: '12px' }}>
              <div style={{ flexShrink: 0, backgroundColor: '#ffffff', padding: '6px', borderRadius: '12px', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}>
                <img src={settings.logo_url} alt="Logo" style={{ height: '48px', width: '48px', objectFit: 'contain' }} />
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <h3 style={{ fontSize: '12px', fontWeight: 'bold', lineHeight: '1.2', textTransform: 'uppercase', letterSpacing: '0.1em', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', color: '#fb923c', margin: 0 }}>{settings.university_name}</h3>
                <h4 style={{ fontSize: '16px', fontWeight: '900', lineHeight: '1.1', textTransform: 'uppercase', letterSpacing: '-0.05em', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', color: '#ffffff', margin: '2px 0 0 0' }}>{settings.header_text}</h4>
                <p style={{ fontSize: '7px', lineHeight: '1.2', marginTop: '2px', fontStyle: 'italic', color: 'rgba(255, 255, 255, 0.6)', margin: 0, display: '-webkit-box', WebkitLineClamp: 1, WebkitBoxOrient: 'vertical', overflow: 'hidden' }}>{settings.campus_address}</p>
              </div>
            </div>

            {/* Main Body */}
            <div style={{ flex: 1, padding: '4px 20px', display: 'flex', gap: '24px', alignItems: 'center', minHeight: 0 }}>
              {/* Photo Container */}
              <div style={{ position: 'relative', flexShrink: 0 }}>
                <div style={{ width: '96px', aspectRatio: '3/4', borderRadius: '8px', overflow: 'hidden', backgroundColor: '#f8fafc', border: '3px solid #ffffff', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}>
                  {studentData.photo ? (
                    <img src={studentData.photo} alt="Student" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                  ) : (
                    <div style={{ width: '100%', height: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#f1f5f9' }}>
                      <User style={{ width: '40px', height: '40px', color: '#cbd5e1' }} />
                    </div>
                  )}
                </div>
                <div style={{ position: 'absolute', bottom: '-4px', right: '-4px', fontSize: '7px', fontWeight: 'bold', padding: '2px 6px', borderRadius: '4px', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.1)', textTransform: 'uppercase', letterSpacing: '-0.02em', backgroundColor: '#f97316', color: '#ffffff' }}>
                  Active
                </div>
              </div>

              {/* Info */}
              <div style={{ flex: 1, display: 'flex', flexDirection: 'column', gap: '12px', minWidth: 0 }}>
                <div style={{ margin: 0 }}>
                  <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>Nama Lengkap</p>
                  <p style={{ 
                    fontSize: studentData.name.length > 60 ? '9px' : studentData.name.length > 30 ? '11px' : '13px', 
                    lineHeight: '1.2',
                    fontWeight: '800', 
                    letterSpacing: '-0.02em', 
                    display: '-webkit-box',
                    WebkitLineClamp: 3,
                    WebkitBoxOrient: 'vertical',
                    overflow: 'hidden',
                    textTransform: 'uppercase', 
                    color: '#0f172a', 
                    margin: 0 
                  }}>{studentData.name || 'FULL NAME'}</p>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '8px' }}>
                  <div style={{ margin: 0 }}>
                    <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>NIM / Student ID</p>
                    <p style={{ fontSize: '12px', fontFamily: 'monospace', fontWeight: '900', color: '#0f172a', margin: 0 }}>{studentData.nim || '000000000'}</p>
                  </div>
                  <div style={{ margin: 0 }}>
                    <p style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', color: '#94a3b8', margin: 0 }}>Program Studi</p>
                    <p style={{ fontSize: '10px', fontWeight: 'bold', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', textTransform: 'uppercase', color: '#ea580c', margin: 0 }}>{studentData.prodi || 'STUDY PROGRAM'}</p>
                  </div>
                </div>
              </div>

              {/* QR Code Container */}
              <div style={{ flexShrink: 0, padding: '4px', backgroundColor: '#ffffff', borderRadius: '6px', border: '1px solid #f1f5f9', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)' }}>
                <QRCodeSVG 
                  value={`STUDENT_ID:${studentData.nim || '00000000'}`} 
                  size={45}
                  level="H"
                  includeMargin={false}
                />
              </div>
            </div>

            {/* Footer */}
            <div style={{ padding: '8px 20px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexShrink: 0, backgroundColor: '#f8fafc', borderTop: '1px solid #f1f5f9' }}>
              <span style={{ fontSize: '8px', fontWeight: 'bold', textTransform: 'uppercase', letterSpacing: '0.1em', fontStyle: 'italic', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', maxWidth: '80%', color: '#94a3b8' }}>{settings.campus_slogan}</span>
              <div style={{ display: 'flex', gap: '4px' }}>
                <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#0f172a' }}></div>
                <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#f97316' }}></div>
                <div style={{ width: '6px', height: '6px', borderRadius: '50%', backgroundColor: '#cbd5e1' }}></div>
              </div>
            </div>
          </div>
        </div>

        {/* Back Side */}
        <div ref={hiddenBackCardRef} style={{ width: '400px', height: '252px', backgroundColor: '#f8fafc', borderRadius: '16px', overflow: 'hidden', border: '1px solid #e2e8f0', position: 'relative', marginTop: '20px' }}>
          {/* Background Image Layer */}
          {settings.bg_image_url && (
            <div style={{ position: 'absolute', inset: 0, backgroundImage: `url(${settings.bg_image_url})`, backgroundSize: 'cover', backgroundPosition: 'center', opacity: 0.15, zIndex: 0 }}></div>
          )}
          
          {/* White Grid Overlay */}
          <div style={{ position: 'absolute', inset: 0, backgroundImage: 'linear-gradient(to right, #ffffff 1px, transparent 1px), linear-gradient(to bottom, #ffffff 1px, transparent 1px)', backgroundSize: '20px 20px', zIndex: 0 }}></div>

          {/* Magnetic Stripe Simulation */}
          <div style={{ position: 'absolute', top: '20px', left: 0, width: '100%', height: '40px', backgroundColor: '#1e293b', zIndex: 1 }}></div>

          {/* Content Layer */}
          <div style={{ position: 'relative', zIndex: 10, height: '100%', display: 'flex', flexDirection: 'column', paddingTop: '70px', paddingLeft: '20px', paddingRight: '20px' }}>
            <div style={{ flex: 1 }}>
              <h5 style={{ fontSize: '9px', fontWeight: 'bold', color: '#0f172a', marginBottom: '8px', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Ketentuan Penggunaan:</h5>
              <ul style={{ padding: 0, margin: 0, listStyle: 'none' }}>
                {[
                  "Kartu ini adalah milik Universitas Komputama.",
                  "Kartu ini tidak dapat dipindahtangankan kepada orang lain.",
                  "Apabila kartu ini hilang, harap segera melapor ke bagian administrasi.",
                  "Kartu ini wajib dibawa selama berada di lingkungan kampus.",
                  "Penyalahgunaan kartu ini akan dikenakan sanksi sesuai peraturan."
                ].map((term, idx) => (
                  <li key={idx} style={{ fontSize: '7px', color: '#64748b', marginBottom: '3px', display: 'flex', gap: '4px' }}>
                    <span>{idx + 1}.</span>
                    <span>{term}</span>
                  </li>
                ))}
              </ul>
            </div>

            {/* Signature Area replaced with QR Codes */}
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', marginBottom: '15px' }}>
              <div style={{ textAlign: 'center' }}>
                <div style={{ padding: '2px', backgroundColor: '#ffffff', borderRadius: '4px', border: '1px solid #f1f5f9', marginBottom: '4px', display: 'inline-block' }}>
                  <QRCodeSVG 
                    value={`SIGN_STUDENT:${studentData.nim || '00000000'}`} 
                    size={35}
                    level="M"
                  />
                </div>
                <p style={{ fontSize: '7px', color: '#94a3b8', textAlign: 'center', margin: 0 }}>Tanda Tangan Mahasiswa</p>
              </div>
              <div style={{ textAlign: 'center' }}>
                <p style={{ fontSize: '7px', color: '#0f172a', fontWeight: 'bold', margin: '0 0 4px 0' }}>{settings.university_name}</p>
                <div style={{ padding: '2px', backgroundColor: '#ffffff', borderRadius: '4px', border: '1px solid #f1f5f9', marginBottom: '4px', display: 'inline-block' }}>
                  <QRCodeSVG 
                    value={`SIGN_REKTOR:${settings.university_name}`} 
                    size={35}
                    level="M"
                  />
                </div>
                <p style={{ fontSize: '7px', color: '#0f172a', fontWeight: 'bold', margin: 0 }}>Rektor</p>
              </div>
            </div>

            {/* Footer Info */}
            <div style={{ borderTop: '1px solid #f1f5f9', paddingTop: '8px', paddingBottom: '8px', display: 'flex', justifyContent: 'center' }}>
              <p style={{ fontSize: '6px', color: '#94a3b8', margin: 0, textAlign: 'center' }}>{settings.campus_address}</p>
            </div>
          </div>
        </div>
      </div>

      <style>{`
        @media print {
          /* Hide everything by default */
          body * {
            visibility: hidden;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }
          
          /* Show only the card and its contents */
          .printable-card, 
          .printable-card * {
            visibility: visible !important;
          }

          /* Position the card at the top left of the printed page */
          .printable-card {
            position: fixed !important;
            left: 50% !important;
            top: 20px !important;
            transform: translateX(-50%) !important;
            width: 400px !important;
            height: 252px !important; /* Fixed aspect ratio for print */
            margin: 0 !important;
            padding: 0 !important;
            border: 1px solid #ddd !important;
            box-shadow: none !important;
            border-radius: 20px !important;
            overflow: hidden !important;
            z-index: 9999 !important;
          }

          /* Ensure background images and colors are forced to print */
          .printable-card .absolute {
            display: block !important;
          }
          
          /* Fix for background gradients and images in print */
          * {
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }

          /* Hide UI elements explicitly */
          nav, footer, .no-print, button, .bg-stone-50 {
            display: none !important;
          }
        }
      `}</style>
    </div>
  );
}
