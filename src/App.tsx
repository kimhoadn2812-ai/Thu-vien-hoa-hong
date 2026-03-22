/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import { 
  Flower, 
  Search, 
  Filter, 
  Info, 
  Droplets, 
  Sun, 
  Sprout, 
  Scissors, 
  ShieldAlert, 
  Plus, 
  FileUp, 
  MessageCircle, 
  X, 
  Edit,
  ChevronRight,
  ChevronLeft,
  ArrowRight,
  Send,
  Loader2,
  Menu
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { Swiper, SwiperSlide } from 'swiper/react';
import { Autoplay, Navigation, Pagination } from 'swiper/modules';
import * as XLSX from 'xlsx';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import { GoogleGenAI } from "@google/genai";

// Import styles
import 'swiper/css';
import 'swiper/css/navigation';
import 'swiper/css/pagination';

// Types and Constants
import { Rose, CareStep } from './types';
import { MOCK_ROSES } from './constants';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [roses, setRoses] = useState<Rose[]>([]);
  const [filteredRoses, setFilteredRoses] = useState<Rose[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedType, setSelectedType] = useState<string>('All');
  const [selectedRose, setSelectedRose] = useState<Rose | null>(null);
  const [isAddingRose, setIsAddingRose] = useState(false);
  const [isChatOpen, setIsChatOpen] = useState(false);
  const [activeTab, setActiveTab] = useState('home');
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);

  // Initialize data
  useEffect(() => {
    const savedRoses = localStorage.getItem('ba-na-roses');
    if (savedRoses !== null) {
      setRoses(JSON.parse(savedRoses));
    } else {
      setRoses(MOCK_ROSES);
      localStorage.setItem('ba-na-roses', JSON.stringify(MOCK_ROSES));
    }
  }, []);

  // Filter logic
  useEffect(() => {
    let result = roses;
    if (selectedType !== 'All') {
      result = result.filter(r => r.type === selectedType);
    }
    if (searchTerm) {
      result = result.filter(r => 
        r.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
        r.origin.toLowerCase().includes(searchTerm.toLowerCase())
      );
    }
    setFilteredRoses(result);
  }, [roses, searchTerm, selectedType]);

  const handleAddRose = (newRose: Rose) => {
    const updated = [newRose, ...roses];
    setRoses(updated);
    localStorage.setItem('ba-na-roses', JSON.stringify(updated));
    setIsAddingRose(false);
  };

  const handleUpdateRose = (updatedRose: Rose) => {
    const updated = roses.map(r => r.id === updatedRose.id ? updatedRose : r);
    setRoses(updated);
    localStorage.setItem('ba-na-roses', JSON.stringify(updated));
  };

  const handleDeleteRose = (id: string) => {
    const updated = roses.filter(r => r.id !== id);
    setRoses(updated);
    localStorage.setItem('ba-na-roses', JSON.stringify(updated));
  };

  const handleClearAll = () => {
    setRoses([]);
    localStorage.setItem('ba-na-roses', JSON.stringify([]));
  };

  const handleResetDefault = () => {
    setRoses(MOCK_ROSES);
    localStorage.setItem('ba-na-roses', JSON.stringify(MOCK_ROSES));
  };

  const handleImportExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws) as any[];

      const importedRoses: Rose[] = data.map((item, index) => ({
        id: Date.now().toString() + index,
        name: item.name || 'Unknown Rose',
        type: item.type || 'Others',
        origin: item.origin || 'Unknown',
        height: item.height || 'N/A',
        flowerSize: item.flower_size || 'N/A',
        bloomDuration: item.bloom_duration || 'N/A',
        characteristics: item.characteristics || '',
        images: ['https://images.unsplash.com/photo-1558905619-171426d1c0d7?auto=format&fit=crop&q=80&w=800&h=600'],
        description: item.description || '',
        fragrance: item.fragrance || '',
        careTechnique: item.care_technique || ''
      }));

      const updated = [...importedRoses, ...roses];
      setRoses(updated);
      localStorage.setItem('ba-na-roses', JSON.stringify(updated));
      alert(`Imported ${importedRoses.length} roses successfully!`);
    };
    reader.readAsBinaryString(file);
  };

  const navItems = [
    { id: 'home', label: 'Trang chủ' },
    { id: 'library', label: 'Thư viện hoa' },
    { id: 'care', label: 'Chăm sóc' },
    { id: 'manage', label: 'Quản lý' },
  ];

  return (
    <div className="min-h-screen flex flex-col">
      {/* Navbar */}
      <nav className="sticky top-0 z-50 glass shadow-sm px-6 py-4 flex items-center justify-between">
        <div className="flex items-center gap-2 cursor-pointer" onClick={() => setActiveTab('home')}>
          <div className="w-10 h-10 bg-rose-500 rounded-full flex items-center justify-center text-white shadow-lg">
            <Flower size={24} />
          </div>
          <span className="text-xl font-serif font-bold tracking-tight text-rose-800">Ba Na Rose Library</span>
        </div>

        {/* Desktop Nav */}
        <div className="hidden md:flex items-center gap-8">
          {navItems.map(item => (
            <button
              key={item.id}
              onClick={() => setActiveTab(item.id)}
              className={cn(
                "text-sm font-medium transition-colors hover:text-rose-500",
                activeTab === item.id ? "text-rose-600 border-b-2 border-rose-500" : "text-stone-600"
              )}
            >
              {item.label}
            </button>
          ))}
        </div>

        <div className="md:hidden">
          <button onClick={() => setIsMobileMenuOpen(!isMobileMenuOpen)} className="p-2 text-stone-600">
            <Menu size={24} />
          </button>
        </div>
      </nav>

      {/* Mobile Menu */}
      <AnimatePresence>
        {isMobileMenuOpen && (
          <motion.div
            initial={{ opacity: 0, y: -20 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -20 }}
            className="fixed inset-0 z-40 bg-white pt-20 px-6 md:hidden"
          >
            <div className="flex flex-col gap-6">
              {navItems.map(item => (
                <button
                  key={item.id}
                  onClick={() => {
                    setActiveTab(item.id);
                    setIsMobileMenuOpen(false);
                  }}
                  className={cn(
                    "text-2xl font-serif text-left",
                    activeTab === item.id ? "text-rose-600" : "text-stone-600"
                  )}
                >
                  {item.label}
                </button>
              ))}
            </div>
          </motion.div>
        )}
      </AnimatePresence>

      <main className="flex-grow">
        {activeTab === 'home' && <HomeView onExplore={() => setActiveTab('library')} />}
        {activeTab === 'library' && (
          <LibraryView 
            roses={filteredRoses} 
            searchTerm={searchTerm} 
            setSearchTerm={setSearchTerm}
            selectedType={selectedType}
            setSelectedType={setSelectedType}
            onSelectRose={setSelectedRose}
          />
        )}
        {activeTab === 'care' && <CareView />}
        {activeTab === 'manage' && (
          <ManageView 
            roses={roses}
            onAddRose={handleAddRose} 
            onUpdateRose={handleUpdateRose}
            onDeleteRose={handleDeleteRose}
            onClearAll={handleClearAll}
            onResetDefault={handleResetDefault}
            onImportExcel={handleImportExcel} 
          />
        )}
      </main>

      {/* Footer */}
      <footer className="bg-stone-900 text-stone-400 py-12 px-6">
        <div className="max-w-7xl mx-auto grid grid-cols-1 md:grid-cols-3 gap-12">
          <div>
            <h3 className="text-white font-serif text-xl mb-4">Ba Na Hills Rose Library</h3>
            <p className="text-sm leading-relaxed">
              Khám phá vẻ đẹp kiêu sa của hàng trăm giống hoa hồng tại Làng Pháp, Sun World Ba Na Hills. 
              Nơi hội tụ tinh hoa thiên nhiên và kiến trúc châu Âu.
            </p>
          </div>
          <div>
            <h4 className="text-white font-medium mb-4">Liên kết nhanh</h4>
            <ul className="space-y-2 text-sm">
              <li><button onClick={() => setActiveTab('home')}>Trang chủ</button></li>
              <li><button onClick={() => setActiveTab('library')}>Thư viện hoa</button></li>
              <li><button onClick={() => setActiveTab('care')}>Quy trình chăm sóc</button></li>
            </ul>
          </div>
          <div>
            <h4 className="text-white font-medium mb-4">Thông tin liên hệ</h4>
            <p className="text-sm">Địa chỉ: Hòa Ninh, Hòa Vang, Đà Nẵng, Việt Nam</p>
            <p className="text-sm">Email: info@banahills.sunworld.vn</p>
          </div>
        </div>
        <div className="max-w-7xl mx-auto mt-12 pt-8 border-t border-stone-800 text-center text-xs">
          © 2026 Sun World Ba Na Hills. All rights reserved.
        </div>
      </footer>

      {/* Rose Detail Modal */}
      <AnimatePresence>
        {selectedRose && (
          <RoseDetailModal 
            rose={selectedRose} 
            onClose={() => setSelectedRose(null)} 
          />
        )}
      </AnimatePresence>

      {/* Chatbot */}
      <Chatbot isOpen={isChatOpen} setIsOpen={setIsChatOpen} />
    </div>
  );
}

// --- Sub-components ---

function HomeView({ onExplore }: { onExplore: () => void }) {
  const slides = [
    {
      url: 'https://images.unsplash.com/photo-1558905619-171426d1c0d7?auto=format&fit=crop&q=80&w=1920&h=1080',
      title: 'Thiên đường hoa hồng',
      subtitle: 'Giữa lòng Làng Pháp cổ kính'
    },
    {
      url: 'https://images.unsplash.com/photo-1518709268805-4e9042af9f23?auto=format&fit=crop&q=80&w=1920&h=1080',
      title: 'Hương sắc châu Âu',
      subtitle: 'Hơn 50 giống hoa hồng ngoại nhập'
    },
    {
      url: 'https://images.unsplash.com/photo-1496062031456-07b8f162a322?auto=format&fit=crop&q=80&w=1920&h=1080',
      title: 'Vẻ đẹp vĩnh cửu',
      subtitle: 'Nơi tình yêu nở rộ tại Bà Nà Hills'
    }
  ];

  return (
    <div className="relative">
      <Swiper
        modules={[Autoplay, Pagination, Navigation]}
        autoplay={{ delay: 5000 }}
        pagination={{ clickable: true }}
        navigation
        className="h-[70vh] md:h-[85vh]"
      >
        {slides.map((slide, idx) => (
          <SwiperSlide key={idx}>
            <div className="relative w-full h-full">
              <img 
                src={slide.url} 
                alt={slide.title} 
                className="w-full h-full object-cover"
                referrerPolicy="no-referrer"
              />
              <div className="absolute inset-0 bg-black/30 flex flex-col items-center justify-center text-white text-center px-6">
                <motion.h1 
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  transition={{ delay: 0.2 }}
                  className="text-5xl md:text-7xl font-serif mb-4"
                >
                  {slide.title}
                </motion.h1>
                <motion.p 
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  transition={{ delay: 0.4 }}
                  className="text-xl md:text-2xl font-light mb-8"
                >
                  {slide.subtitle}
                </motion.p>
                <motion.button
                  initial={{ opacity: 0, scale: 0.9 }}
                  animate={{ opacity: 1, scale: 1 }}
                  transition={{ delay: 0.6 }}
                  onClick={onExplore}
                  className="bg-rose-600 hover:bg-rose-700 text-white px-8 py-3 rounded-full flex items-center gap-2 transition-all shadow-xl"
                >
                  Khám phá ngay <ArrowRight size={20} />
                </motion.button>
              </div>
            </div>
          </SwiperSlide>
        ))}
      </Swiper>

      <section className="py-20 px-6 max-w-7xl mx-auto">
        <div className="grid grid-cols-1 md:grid-cols-2 gap-16 items-center">
          <div>
            <span className="text-rose-500 font-medium tracking-widest uppercase text-sm">Về chúng tôi</span>
            <h2 className="text-4xl md:text-5xl font-serif mt-4 mb-6 leading-tight">Thư viện hoa hồng lớn nhất miền Trung</h2>
            <p className="text-stone-600 leading-relaxed mb-6">
              Tọa lạc tại đỉnh núi Chúa, Thư viện hoa hồng Bà Nà Hills là nơi bảo tồn và trưng bày hàng ngàn gốc hồng quý hiếm từ khắp nơi trên thế giới như Anh, Pháp, Nhật Bản...
            </p>
            <p className="text-stone-600 leading-relaxed">
              Với khí hậu mát mẻ quanh năm, đây là môi trường lý tưởng để những đóa hồng khoe sắc thắm, tạo nên một không gian lãng mạn đậm chất châu Âu giữa lòng Đà Nẵng.
            </p>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <img src="https://images.unsplash.com/photo-1558905619-171426d1c0d7?auto=format&fit=crop&q=80&w=400&h=500" className="rounded-2xl shadow-lg mt-8" referrerPolicy="no-referrer" />
            <img src="https://images.unsplash.com/photo-1518709268805-4e9042af9f23?auto=format&fit=crop&q=80&w=400&h=500" className="rounded-2xl shadow-lg" referrerPolicy="no-referrer" />
          </div>
        </div>
      </section>
    </div>
  );
}

const typeLabels: Record<string, string> = {
  'Climbing': 'Hoa hồng leo',
  'Semi-climbing': 'Hoa hồng bán leo',
  'Shrub': 'Hoa hồng bụi',
  'Others': 'Khác'
};

function LibraryView({ 
  roses, 
  searchTerm, 
  setSearchTerm, 
  selectedType, 
  setSelectedType,
  onSelectRose
}: any) {
  const categories = [
    { 
      id: 'Climbing', 
      label: 'Hoa hồng leo', 
      description: 'Giống hồng có khả năng leo bám mạnh mẽ, lý tưởng cho vòm cổng và tường rào.',
      image: 'https://images.unsplash.com/photo-1558905619-171426d1c0d7?auto=format&fit=crop&q=80&w=800&h=600',
      count: roses.filter((r: Rose) => r.type === 'Climbing').length
    },
    { 
      id: 'Semi-climbing', 
      label: 'Hoa hồng bán leo', 
      description: 'Sự kết hợp hoàn hảo giữa hồng bụi và hồng leo, dễ dàng tạo dáng và uốn nắn.',
      image: 'https://images.unsplash.com/photo-1518709268805-4e9042af9f23?auto=format&fit=crop&q=80&w=800&h=600',
      count: roses.filter((r: Rose) => r.type === 'Semi-climbing').length
    },
    { 
      id: 'Shrub', 
      label: 'Hoa hồng bụi', 
      description: 'Dáng cây gọn gàng, sai hoa, phù hợp trồng bồn hoặc trang trí sân vườn nhỏ.',
      image: 'https://images.unsplash.com/photo-1496062031456-07b8f162a322?auto=format&fit=crop&q=80&w=800&h=600',
      count: roses.filter((r: Rose) => r.type === 'Shrub').length
    },
    { 
      id: 'Others', 
      label: 'Khác', 
      description: 'Các giống hồng đặc biệt, hồng cổ và các loại lai tạo độc đáo khác.',
      image: 'https://images.unsplash.com/photo-1533228890825-657a890ce2c3?auto=format&fit=crop&q=80&w=800&h=600',
      count: roses.filter((r: Rose) => r.type === 'Others').length
    }
  ];

  const isListView = selectedType !== 'All' || searchTerm !== '';

  return (
    <div className="py-12 px-6 max-w-7xl mx-auto min-h-[60vh]">
      <div className="text-center mb-12">
        <h2 className="text-4xl font-serif mb-4">Thư viện hoa hồng</h2>
        <p className="text-stone-500 max-w-2xl mx-auto">
          Khám phá bộ sưu tập hàng ngàn giống hoa hồng quý hiếm tại Bà Nà Hills, được phân loại theo đặc tính sinh trưởng.
        </p>
      </div>

      <div className="flex flex-col md:flex-row gap-6 mb-12 items-center justify-between">
        <div className="relative w-full md:w-96">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-stone-400" size={20} />
          <input 
            type="text" 
            placeholder="Tìm tên hoa, nguồn gốc..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            className="w-full pl-10 pr-4 py-3 rounded-xl border border-stone-200 focus:outline-none focus:ring-2 focus:ring-rose-200 transition-all shadow-sm"
          />
        </div>
        
        {isListView && (
          <button 
            onClick={() => {
              setSelectedType('All');
              setSearchTerm('');
            }}
            className="flex items-center gap-2 text-stone-500 hover:text-rose-600 font-medium transition-colors"
          >
            <ChevronLeft size={20} /> Quay lại danh mục chính
          </button>
        )}
      </div>

      {!isListView ? (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-8">
          {categories.map((cat) => (
            <motion.div
              whileHover={{ y: -10 }}
              key={cat.id}
              onClick={() => setSelectedType(cat.id)}
              className="group cursor-pointer bg-white rounded-3xl overflow-hidden shadow-sm hover:shadow-2xl transition-all border border-stone-100 flex flex-col h-full"
            >
              <div className="relative h-48 overflow-hidden">
                <img 
                  src={cat.image} 
                  alt={cat.label} 
                  className="w-full h-full object-cover transition-transform duration-700 group-hover:scale-110"
                  referrerPolicy="no-referrer"
                />
                <div className="absolute inset-0 bg-gradient-to-t from-black/60 to-transparent flex items-end p-6">
                  <span className="text-white font-serif text-2xl">{cat.label}</span>
                </div>
              </div>
              <div className="p-6 flex flex-col flex-grow">
                <p className="text-stone-500 text-sm mb-4 flex-grow">{cat.description}</p>
                <div className="flex items-center justify-between mt-auto pt-4 border-t border-stone-50">
                  <span className="text-rose-600 font-bold text-sm">{cat.count} giống hoa</span>
                  <div className="w-8 h-8 bg-rose-50 text-rose-600 rounded-full flex items-center justify-center group-hover:bg-rose-600 group-hover:text-white transition-all">
                    <ChevronRight size={18} />
                  </div>
                </div>
              </div>
            </motion.div>
          ))}
        </div>
      ) : (
        <>
          <div className="mb-8 flex items-center gap-4">
            <h3 className="text-2xl font-serif text-stone-800">
              {searchTerm ? `Kết quả tìm kiếm cho "${searchTerm}"` : typeLabels[selectedType]}
            </h3>
            <span className="px-3 py-1 bg-rose-50 text-rose-600 text-xs font-bold rounded-full">
              {roses.length} kết quả
            </span>
          </div>
          
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-8">
            {roses.map((rose: Rose) => (
              <motion.div
                layout
                initial={{ opacity: 0, scale: 0.9 }}
                animate={{ opacity: 1, scale: 1 }}
                key={rose.id}
                onClick={() => onSelectRose(rose)}
                className="group cursor-pointer bg-white rounded-2xl overflow-hidden shadow-sm hover:shadow-xl transition-all border border-stone-100"
              >
                <div className="relative h-64 overflow-hidden">
                  <img 
                    src={rose.images[0]} 
                    alt={rose.name} 
                    className="w-full h-full object-cover transition-transform duration-500 group-hover:scale-110"
                    referrerPolicy="no-referrer"
                  />
                  <div className="absolute top-4 right-4 bg-white/90 backdrop-blur px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider text-rose-600">
                    {typeLabels[rose.type] || rose.type}
                  </div>
                </div>
                <div className="p-5">
                  <h3 className="text-xl font-serif mb-1 group-hover:text-rose-600 transition-colors">{rose.name}</h3>
                  <p className="text-stone-400 text-sm flex items-center gap-1">
                    <Info size={14} /> {rose.origin}
                  </p>
                </div>
              </motion.div>
            ))}
          </div>

          {roses.length === 0 && (
            <div className="text-center py-20 bg-stone-50 rounded-3xl border-2 border-dashed border-stone-200">
              <p className="text-stone-400 italic">Không tìm thấy loại hoa nào phù hợp...</p>
              <button 
                onClick={() => {
                  setSelectedType('All');
                  setSearchTerm('');
                }}
                className="mt-4 text-rose-600 font-bold hover:underline"
              >
                Quay lại xem tất cả
              </button>
            </div>
          )}
        </>
      )}
    </div>
  );
}

function RoseDetailModal({ rose, onClose }: { rose: Rose, onClose: () => void }) {
  return (
    <motion.div 
      initial={{ opacity: 0 }}
      animate={{ opacity: 1 }}
      exit={{ opacity: 0 }}
      className="fixed inset-0 z-[60] flex items-center justify-center p-4 md:p-8"
    >
      <div className="absolute inset-0 bg-stone-900/60 backdrop-blur-sm" onClick={onClose} />
      <motion.div 
        initial={{ y: 50, opacity: 0 }}
        animate={{ y: 0, opacity: 1 }}
        exit={{ y: 50, opacity: 0 }}
        className="relative w-full max-w-5xl bg-white rounded-3xl overflow-hidden shadow-2xl flex flex-col md:flex-row max-h-[90vh]"
      >
        <button 
          onClick={onClose}
          className="absolute top-4 right-4 z-10 p-2 bg-white/80 backdrop-blur rounded-full text-stone-600 hover:text-rose-600 transition-colors"
        >
          <X size={24} />
        </button>

        <div className="w-full md:w-1/2 h-64 md:h-auto">
          <Swiper
            modules={[Navigation, Pagination]}
            navigation
            pagination={{ clickable: true }}
            className="h-full"
          >
            {rose.images.map((img, idx) => (
              <SwiperSlide key={idx}>
                <img 
                  src={img} 
                  alt={rose.name} 
                  className="w-full h-full object-cover"
                  referrerPolicy="no-referrer"
                />
              </SwiperSlide>
            ))}
          </Swiper>
        </div>

        <div className="w-full md:w-1/2 p-8 md:p-12 overflow-y-auto">
          <span className="text-rose-500 font-bold text-xs uppercase tracking-widest">
            {typeLabels[rose.type] || rose.type}
          </span>
          <h2 className="text-4xl font-serif mt-2 mb-4">{rose.name}</h2>
          <p className="text-stone-600 mb-8 leading-relaxed">{rose.description}</p>

          <div className="grid grid-cols-2 gap-6 mb-8">
            <div className="space-y-1">
              <p className="text-xs text-stone-400 uppercase font-bold">Nguồn gốc</p>
              <p className="text-stone-800 font-medium">{rose.origin}</p>
            </div>
            <div className="space-y-1">
              <p className="text-xs text-stone-400 uppercase font-bold">Kích thước cây</p>
              <p className="text-stone-800 font-medium">{rose.height}</p>
            </div>
            <div className="space-y-1">
              <p className="text-xs text-stone-400 uppercase font-bold">Kích thước hoa</p>
              <p className="text-stone-800 font-medium">{rose.flowerSize}</p>
            </div>
            <div className="space-y-1">
              <p className="text-xs text-stone-400 uppercase font-bold">Độ bền hoa</p>
              <p className="text-stone-800 font-medium">{rose.bloomDuration}</p>
            </div>
            <div className="space-y-1">
              <p className="text-xs text-stone-400 uppercase font-bold">Mùi thơm</p>
              <p className="text-stone-800 font-medium">{rose.fragrance || 'Hương thơm nhẹ'}</p>
            </div>
          </div>

          <div className="space-y-4">
            <div className="p-6 bg-rose-50 rounded-2xl border border-rose-100">
              <h4 className="font-bold text-rose-800 mb-2 flex items-center gap-2">
                <Sprout size={18} /> Đặc điểm sinh trưởng
              </h4>
              <p className="text-sm text-rose-700 leading-relaxed">{rose.characteristics}</p>
            </div>

            {rose.careTechnique && (
              <div className="p-6 bg-leaf-50 rounded-2xl border border-leaf-100">
                <h4 className="font-bold text-leaf-800 mb-2 flex items-center gap-2">
                  <Droplets size={18} /> Kỹ thuật chăm sóc riêng
                </h4>
                <p className="text-sm text-leaf-700 leading-relaxed">{rose.careTechnique}</p>
              </div>
            )}
          </div>
        </div>
      </motion.div>
    </motion.div>
  );
}

function CareView() {
  const steps: CareStep[] = [
    {
      title: 'Ánh sáng',
      description: 'Hoa hồng cần ít nhất 6-8 tiếng ánh sáng mặt trời trực tiếp mỗi ngày để nở hoa đẹp nhất.',
      icon: 'Sun'
    },
    {
      title: 'Tưới nước',
      description: 'Tưới vào sáng sớm, tránh tưới lên lá để ngăn ngừa nấm bệnh. Đảm bảo đất thoát nước tốt.',
      icon: 'Droplets'
    },
    {
      title: 'Đất trồng',
      description: 'Sử dụng đất tơi xốp, giàu mùn hữu cơ, độ pH lý tưởng từ 6.0 đến 6.5.',
      icon: 'Sprout'
    },
    {
      title: 'Bón phân',
      description: 'Bón định kỳ 15-20 ngày/lần bằng phân hữu cơ hoặc phân NPK chuyên dụng cho hoa hồng.',
      icon: 'Plus'
    },
    {
      title: 'Cắt tỉa',
      description: 'Cắt bỏ hoa tàn, cành già, cành bệnh để cây tập trung dinh dưỡng nuôi mầm mới.',
      icon: 'Scissors'
    },
    {
      title: 'Phòng bệnh',
      description: 'Theo dõi thường xuyên để phát hiện sớm bọ trĩ, nhện đỏ hoặc bệnh đốm đen, rỉ sắt.',
      icon: 'ShieldAlert'
    }
  ];

  const IconMap: any = {
    Sun: <Sun className="text-amber-500" />,
    Droplets: <Droplets className="text-blue-500" />,
    Sprout: <Sprout className="text-green-500" />,
    Plus: <Plus className="text-rose-500" />,
    Scissors: <Scissors className="text-stone-500" />,
    ShieldAlert: <ShieldAlert className="text-red-500" />
  };

  return (
    <div className="py-20 px-6 max-w-7xl mx-auto">
      <div className="text-center mb-16">
        <h2 className="text-4xl font-serif mb-4">Quy trình chăm sóc</h2>
        <p className="text-stone-500">Bí quyết để những đóa hồng luôn rực rỡ tại Bà Nà Hills</p>
      </div>

      <div className="relative">
        {/* Vertical line for desktop */}
        <div className="hidden md:block absolute left-1/2 top-0 bottom-0 w-0.5 bg-stone-200 -translate-x-1/2" />

        <div className="space-y-12 md:space-y-0">
          {steps.map((step, idx) => (
            <div key={idx} className={cn(
              "flex flex-col md:flex-row items-center gap-8 md:gap-0",
              idx % 2 === 0 ? "md:flex-row" : "md:flex-row-reverse"
            )}>
              <div className="w-full md:w-1/2 flex justify-center md:justify-end px-8">
                <div className={cn(
                  "bg-white p-8 rounded-3xl shadow-sm border border-stone-100 max-w-sm transition-all hover:shadow-md",
                  idx % 2 === 0 ? "md:text-right" : "md:text-left"
                )}>
                  <h3 className="text-xl font-bold mb-3 text-stone-800">{step.title}</h3>
                  <p className="text-stone-500 text-sm leading-relaxed">{step.description}</p>
                </div>
              </div>

              <div className="relative z-10 w-12 h-12 bg-white rounded-full border-4 border-stone-50 flex items-center justify-center shadow-md">
                {IconMap[step.icon]}
              </div>

              <div className="hidden md:block w-1/2" />
            </div>
          ))}
        </div>
      </div>

      <div className="mt-20 bg-rose-50 rounded-3xl p-8 md:p-12 text-center border border-rose-100">
        <h3 className="text-2xl font-serif text-rose-800 mb-4">Bạn cần tư vấn thêm?</h3>
        <p className="text-rose-600 mb-8 max-w-2xl mx-auto">
          Nếu bạn gặp vấn đề cụ thể với cây hoa hồng của mình, hãy nhấn vào biểu tượng tin nhắn ở góc dưới bên phải để trò chuyện trực tiếp với "Trợ lý Hoa hồng" của chúng tôi.
        </p>
        <button 
          onClick={() => {
            const btn = document.querySelector('button[class*="fixed bottom-6"]') as HTMLButtonElement;
            if (btn) btn.click();
          }}
          className="bg-rose-600 text-white px-8 py-3 rounded-full font-bold shadow-lg hover:bg-rose-700 transition-colors"
        >
          Trò chuyện ngay
        </button>
      </div>
    </div>
  );
}

function ManageView({ roses, onAddRose, onUpdateRose, onDeleteRose, onClearAll, onResetDefault, onImportExcel }: any) {
  const [editingId, setEditingId] = useState<string | null>(null);
  const [formData, setFormData] = useState({
    name: '',
    type: 'Shrub',
    origin: '',
    height: '',
    flowerSize: '',
    bloomDuration: '',
    characteristics: '',
    description: '',
    imageUrl: '',
    fragrance: '',
    careTechnique: ''
  });

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      if (!file.type.includes('jpeg') && !file.type.includes('jpg')) {
        alert('Vui lòng chọn file hình ảnh định dạng .jpg');
        return;
      }
      const reader = new FileReader();
      reader.onloadend = () => {
        setFormData({ ...formData, imageUrl: reader.result as string });
      };
      reader.readAsDataURL(file);
    }
  };

  const handleEdit = (rose: Rose) => {
    setEditingId(rose.id);
    setFormData({
      name: rose.name,
      type: rose.type,
      origin: rose.origin,
      height: rose.height,
      flowerSize: rose.flowerSize,
      bloomDuration: rose.bloomDuration,
      characteristics: rose.characteristics,
      description: rose.description,
      imageUrl: rose.images[0],
      fragrance: rose.fragrance || '',
      careTechnique: rose.careTechnique || ''
    });
    // Scroll to form
    const formElement = document.getElementById('manage-form');
    if (formElement) {
      formElement.scrollIntoView({ behavior: 'smooth' });
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formData.imageUrl) {
      alert('Vui lòng chọn hình ảnh cho hoa hồng!');
      return;
    }

    if (editingId) {
      const updatedRose: Rose = {
        ...formData,
        id: editingId,
        images: [formData.imageUrl],
        type: formData.type as any
      };
      onUpdateRose(updatedRose);
      setEditingId(null);
      alert('Đã cập nhật thông tin thành công!');
    } else {
      const newRose: Rose = {
        ...formData,
        id: Date.now().toString(),
        images: [formData.imageUrl],
        type: formData.type as any
      };
      onAddRose(newRose);
      alert('Đã thêm hoa mới thành công!');
    }

    setFormData({
      name: '',
      type: 'Shrub',
      origin: '',
      height: '',
      flowerSize: '',
      bloomDuration: '',
      characteristics: '',
      description: '',
      imageUrl: '',
      fragrance: '',
      careTechnique: ''
    });
  };

  return (
    <div className="py-20 px-6 max-w-5xl mx-auto">
      <div className="text-center mb-12">
        <h2 className="text-4xl font-serif mb-4">Quản lý dữ liệu</h2>
        <p className="text-stone-500">Cập nhật giống hoa mới vào thư viện</p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-8 mb-12">
        <div className="bg-white p-8 rounded-3xl shadow-sm border border-stone-100 flex flex-col items-center text-center">
          <div className="w-16 h-16 bg-rose-100 text-rose-600 rounded-2xl flex items-center justify-center mb-4">
            <Plus size={32} />
          </div>
          <h3 className="text-xl font-bold mb-2">Nhập thủ công</h3>
          <p className="text-sm text-stone-500 mb-6">Điền thông tin chi tiết vào form bên dưới</p>
        </div>
        <div className="bg-white p-8 rounded-3xl shadow-sm border border-stone-100 flex flex-col items-center text-center">
          <div className="w-16 h-16 bg-leaf-100 text-leaf-800 rounded-2xl flex items-center justify-center mb-4">
            <FileUp size={32} />
          </div>
          <h3 className="text-xl font-bold mb-2">Import Excel</h3>
          <p className="text-sm text-stone-500 mb-6">Tải lên file .xlsx hoặc .csv để nhập hàng loạt</p>
          <label className="bg-leaf-800 hover:bg-leaf-900 text-white px-6 py-2 rounded-full text-sm cursor-pointer transition-colors">
            Chọn file Excel
            <input type="file" accept=".xlsx, .xls, .csv" onChange={onImportExcel} className="hidden" />
          </label>
        </div>
        <div className="bg-white p-8 rounded-3xl shadow-sm border border-stone-100 flex flex-col items-center text-center">
          <div className="w-16 h-16 bg-red-100 text-red-600 rounded-2xl flex items-center justify-center mb-4">
            <ShieldAlert size={32} />
          </div>
          <h3 className="text-xl font-bold mb-2">Dọn dẹp thư viện</h3>
          <p className="text-sm text-stone-500 mb-6">Xoá toàn bộ hoặc khôi phục mặc định</p>
          <div className="flex flex-wrap gap-2 justify-center">
            <button 
              onClick={onClearAll}
              className="bg-red-600 hover:bg-red-700 text-white px-4 py-2 rounded-full text-xs transition-colors"
            >
              Xoá tất cả
            </button>
            <button 
              onClick={onResetDefault}
              className="bg-stone-800 hover:bg-stone-900 text-white px-4 py-2 rounded-full text-xs transition-colors"
            >
              Khôi phục mặc định
            </button>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-12">
        <div className="lg:col-span-2">
          <form id="manage-form" onSubmit={handleSubmit} className="bg-white p-8 md:p-12 rounded-3xl shadow-sm border border-stone-100">
            <div className="flex justify-between items-center mb-8 border-b pb-4">
              <h3 className="text-2xl font-serif">{editingId ? 'Chỉnh sửa hoa hồng' : 'Thông tin hoa hồng'}</h3>
              {editingId && (
                <button 
                  type="button"
                  onClick={() => {
                    setEditingId(null);
                    setFormData({
                      name: '', type: 'Shrub', origin: '', height: '', flowerSize: '',
                      bloomDuration: '', characteristics: '',
                      description: '', imageUrl: '', fragrance: '', careTechnique: ''
                    });
                  }}
                  className="text-stone-400 hover:text-stone-600 text-sm flex items-center gap-1"
                >
                  <X size={16} /> Huỷ chỉnh sửa
                </button>
              )}
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Tên hoa *</label>
                <input 
                  required
                  value={formData.name}
                  onChange={e => setFormData({...formData, name: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: Red Eden"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Loại hoa</label>
                <select 
                  value={formData.type}
                  onChange={e => setFormData({...formData, type: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none"
                >
                  <option value="Climbing">Hoa hồng leo</option>
                  <option value="Semi-climbing">Bán leo</option>
                  <option value="Shrub">Hoa hồng bụi</option>
                  <option value="Others">Khác</option>
                </select>
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Nguồn gốc</label>
                <input 
                  value={formData.origin}
                  onChange={e => setFormData({...formData, origin: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: Pháp"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Kích thước cây</label>
                <input 
                  value={formData.height}
                  onChange={e => setFormData({...formData, height: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: 2m - 3m"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Kích thước hoa</label>
                <input 
                  value={formData.flowerSize}
                  onChange={e => setFormData({...formData, flowerSize: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: 8cm - 10cm"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-bold text-stone-700">Độ bền hoa</label>
                <input 
                  value={formData.bloomDuration}
                  onChange={e => setFormData({...formData, bloomDuration: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: 5-7 ngày"
                />
              </div>
              <div className="md:col-span-2 space-y-2">
                <label className="text-sm font-bold text-stone-700">Hình ảnh hoa hồng (.jpg) *</label>
                <div className="flex flex-col gap-4">
                  <label className="w-full flex flex-col items-center justify-center px-4 py-6 bg-stone-50 text-stone-500 rounded-xl border-2 border-dashed border-stone-200 cursor-pointer hover:bg-stone-100 transition-colors">
                    <Plus size={24} className="mb-2" />
                    <span className="text-sm">Chọn file hình ảnh .jpg</span>
                    <input 
                      type="file" 
                      accept=".jpg, .jpeg" 
                      onChange={handleFileChange} 
                      className="hidden" 
                    />
                  </label>
                  {formData.imageUrl && (
                    <div className="relative w-32 h-32 rounded-xl overflow-hidden border border-stone-200">
                      <img src={formData.imageUrl} className="w-full h-full object-cover" />
                      <button 
                        type="button"
                        onClick={() => setFormData({...formData, imageUrl: ''})}
                        className="absolute top-1 right-1 bg-white/80 p-1 rounded-full text-rose-600"
                      >
                        <X size={16} />
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <div className="md:col-span-2 space-y-2">
                <label className="text-sm font-bold text-stone-700">Mùi thơm</label>
                <input 
                  value={formData.fragrance}
                  onChange={e => setFormData({...formData, fragrance: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none" 
                  placeholder="Ví dụ: Hương trà, hương trái cây, rất thơm..."
                />
              </div>
              <div className="md:col-span-2 space-y-2">
                <label className="text-sm font-bold text-stone-700">Đặc điểm sinh trưởng</label>
                <textarea 
                  value={formData.characteristics}
                  onChange={e => setFormData({...formData, characteristics: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none h-24" 
                  placeholder="Mô tả đặc tính kháng bệnh, màu sắc..."
                />
              </div>
              <div className="md:col-span-2 space-y-2">
                <label className="text-sm font-bold text-stone-700">Kỹ thuật chăm sóc</label>
                <textarea 
                  value={formData.careTechnique}
                  onChange={e => setFormData({...formData, careTechnique: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none h-24" 
                  placeholder="Hướng dẫn cách tưới nước, bón phân, cắt tỉa riêng cho loại này..."
                />
              </div>
              <div className="md:col-span-2 space-y-2">
                <label className="text-sm font-bold text-stone-700">Mô tả chi tiết</label>
                <textarea 
                  value={formData.description}
                  onChange={e => setFormData({...formData, description: e.target.value})}
                  className="w-full px-4 py-3 rounded-xl border border-stone-200 focus:ring-2 focus:ring-rose-200 outline-none h-32" 
                  placeholder="Giới thiệu chung về loài hoa này..."
                />
              </div>
            </div>
            <button 
              type="submit"
              className={cn(
                "mt-8 w-full font-bold py-4 rounded-xl shadow-lg transition-all",
                editingId ? "bg-amber-600 hover:bg-amber-700 text-white" : "bg-rose-600 hover:bg-rose-700 text-white"
              )}
            >
              {editingId ? 'Cập nhật thông tin' : 'Lưu vào thư viện'}
            </button>
          </form>
        </div>

        <div className="bg-white p-8 rounded-3xl shadow-sm border border-stone-100 h-fit">
          <h3 className="text-xl font-serif mb-6 border-b pb-4">Danh sách hiện có ({roses.length})</h3>
          <div className="space-y-4 max-h-[600px] overflow-y-auto pr-2 no-scrollbar">
            {roses.map((rose: Rose) => (
              <div key={rose.id} className="flex items-center justify-between p-3 bg-stone-50 rounded-2xl border border-stone-100 group">
                <div className="flex items-center gap-3">
                  <img src={rose.images[0]} className="w-12 h-12 rounded-lg object-cover" />
                  <div className="max-w-[100px] overflow-hidden">
                    <p className="font-bold text-sm text-stone-800 truncate">{rose.name}</p>
                    <p className="text-[10px] text-stone-500 truncate">{rose.origin}</p>
                  </div>
                </div>
                <div className="flex items-center gap-1">
                  <button 
                    onClick={() => handleEdit(rose)}
                    className="flex items-center gap-1 text-amber-600 hover:text-amber-700 p-2 transition-colors bg-amber-50 hover:bg-amber-100 rounded-lg"
                    title="Chỉnh sửa"
                  >
                    <Edit size={14} />
                  </button>
                  <button 
                    onClick={() => onDeleteRose(rose.id)}
                    className="flex items-center gap-1 text-red-400 hover:text-red-600 p-2 transition-colors bg-red-50 hover:bg-red-100 rounded-lg"
                    title="Xoá"
                  >
                    <X size={14} />
                  </button>
                </div>
              </div>
            ))}
            {roses.length === 0 && (
              <p className="text-center text-stone-400 text-sm py-8 italic">Chưa có dữ liệu</p>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

function Chatbot({ isOpen, setIsOpen }: { isOpen: boolean, setIsOpen: (o: boolean) => void }) {
  const [messages, setMessages] = useState<{role: 'user' | 'bot', text: string}[]>([
    { role: 'bot', text: 'Xin chào! Tôi là trợ lý hoa hồng tại Bà Nà Hills. Tôi có thể giúp gì cho bạn?' }
  ]);
  const [input, setInput] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const scrollRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (scrollRef.current) {
      scrollRef.current.scrollTop = scrollRef.current.scrollHeight;
    }
  }, [messages]);

  const handleSend = async () => {
    if (!input.trim() || isLoading) return;

    const userMsg = input.trim();
    setInput('');
    setMessages(prev => [...prev, { role: 'user', text: userMsg }]);
    setIsLoading(true);

    try {
      const genAI = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || '' });
      const model = genAI.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: userMsg,
        config: {
          systemInstruction: "Bạn là một chuyên gia về hoa hồng tại Sun World Ba Na Hills. Hãy trả lời các câu hỏi về cách chăm sóc, các loại hoa hồng, sâu bệnh và gợi ý loại hoa phù hợp khí hậu Đà Nẵng. Trả lời bằng tiếng Việt, thân thiện và chuyên nghiệp."
        }
      });
      
      const response = await model;
      const botText = response.text || "Xin lỗi, tôi gặp chút trục trặc. Bạn có thể hỏi lại không?";
      setMessages(prev => [...prev, { role: 'bot', text: botText }]);
    } catch (error) {
      console.error(error);
      setMessages(prev => [...prev, { role: 'bot', text: "Tôi không thể kết nối ngay lúc này. Hãy thử lại sau nhé!" }]);
    } finally {
      setIsLoading(false);
    }
  };

  const sampleQuestions = [
    "Hoa hồng leo trồng sao?",
    "Bao lâu thì hoa nở?",
    "Xử lý bọ trĩ thế nào?"
  ];

  return (
    <div className="fixed bottom-6 right-6 z-[100]">
      <AnimatePresence>
        {isOpen && (
          <motion.div
            initial={{ opacity: 0, scale: 0.8, y: 20 }}
            animate={{ opacity: 1, scale: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.8, y: 20 }}
            className="absolute bottom-20 right-0 w-[350px] md:w-[400px] h-[500px] bg-white rounded-3xl shadow-2xl border border-stone-100 flex flex-col overflow-hidden"
          >
            <div className="bg-rose-600 p-4 text-white flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 bg-white/20 rounded-full flex items-center justify-center">
                  <MessageCircle size={18} />
                </div>
                <div>
                  <p className="font-bold text-sm">Trợ lý Hoa hồng</p>
                  <p className="text-[10px] opacity-80">Đang trực tuyến</p>
                </div>
              </div>
              <button onClick={() => setIsOpen(false)} className="hover:bg-white/20 p-1 rounded-lg transition-colors">
                <X size={20} />
              </button>
            </div>

            <div ref={scrollRef} className="flex-grow p-4 overflow-y-auto space-y-4 bg-stone-50">
              {messages.map((msg, idx) => (
                <div key={idx} className={cn(
                  "flex",
                  msg.role === 'user' ? "justify-end" : "justify-start"
                )}>
                  <div className={cn(
                    "max-w-[80%] p-3 rounded-2xl text-sm shadow-sm",
                    msg.role === 'user' 
                      ? "bg-rose-600 text-white rounded-tr-none" 
                      : "bg-white text-stone-800 border border-stone-200 rounded-tl-none"
                  )}>
                    {msg.text}
                  </div>
                </div>
              ))}
              {isLoading && (
                <div className="flex justify-start">
                  <div className="bg-white p-3 rounded-2xl rounded-tl-none border border-stone-200">
                    <Loader2 size={18} className="animate-spin text-rose-500" />
                  </div>
                </div>
              )}
            </div>

            <div className="p-4 bg-white border-t space-y-3">
              <div className="flex gap-2 overflow-x-auto pb-1 no-scrollbar">
                {sampleQuestions.map(q => (
                  <button 
                    key={q}
                    onClick={() => setInput(q)}
                    className="text-[10px] whitespace-nowrap bg-stone-100 hover:bg-rose-50 hover:text-rose-600 px-3 py-1 rounded-full border border-stone-200 transition-colors"
                  >
                    {q}
                  </button>
                ))}
              </div>
              <div className="flex gap-2">
                <input 
                  type="text" 
                  value={input}
                  onChange={e => setInput(e.target.value)}
                  onKeyDown={e => e.key === 'Enter' && handleSend()}
                  placeholder="Nhập câu hỏi của bạn..."
                  className="flex-grow px-4 py-2 bg-stone-100 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-rose-200"
                />
                <button 
                  onClick={handleSend}
                  disabled={isLoading}
                  className="bg-rose-600 text-white p-2 rounded-xl hover:bg-rose-700 transition-colors disabled:opacity-50"
                >
                  <Send size={20} />
                </button>
              </div>
            </div>
          </motion.div>
        )}
      </AnimatePresence>

      <button 
        onClick={() => setIsOpen(!isOpen)}
        className="w-14 h-14 bg-rose-600 text-white rounded-full shadow-2xl flex items-center justify-center hover:scale-110 transition-transform active:scale-95 group relative"
      >
        <MessageCircle size={28} />
        {!isOpen && (
          <div className="absolute right-16 bg-white text-rose-600 px-3 py-1 rounded-lg shadow-lg text-xs font-bold whitespace-nowrap opacity-0 group-hover:opacity-100 transition-opacity border border-rose-100 pointer-events-none">
            Hỏi chuyên gia hoa hồng
          </div>
        )}
      </button>
    </div>
  );
}
