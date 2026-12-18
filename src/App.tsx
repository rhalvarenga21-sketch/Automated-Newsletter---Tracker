import { BarChart3, Download, Menu, Send, X } from 'lucide-react';
import { useState } from 'react';
import { AnalyticsDashboardSection } from './components/AnalyticsDashboardSection';
import { PartnerDispatchSection } from './components/PartnerDispatchSection';
import { INITIAL_CONFIG, INITIAL_CONTACTS } from './data/initialWorkbook';
import {
  CampaignConfig,
  ContactRow,
  ContactStatus,
  NavSectionId,
  WordTemplateMeta,
} from './types/m365';
import { exportSamplePartnersXlsx } from './utils/exportExcel';
import { ExcelImportResult } from './utils/importExcel';

interface NavItem {
  id: NavSectionId;
  label: string;
  breadcrumb: string;
  icon: typeof Send;
}

const NAV_ITEMS: NavItem[] = [
  {
    id: 'dispatch',
    label: 'Send Newsletter',
    breadcrumb: 'Send Newsletter (Excel + Word)',
    icon: Send,
  },
  {
    id: 'dashboard',
    label: 'Analytics Dashboard',
    breadcrumb: 'Analytics & Interactions',
    icon: BarChart3,
  },
];

export default function App() {
  const [activeSection, setActiveSection] = useState<NavSectionId>('dispatch');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [contacts, setContacts] = useState<ContactRow[]>(INITIAL_CONTACTS);
  const [config, setConfig] = useState<CampaignConfig>(INITIAL_CONFIG);
  const [wordTemplate, setWordTemplate] = useState<WordTemplateMeta | null>(null);
  const [excelSourceName, setExcelSourceName] = useState<string | null>(null);

  const activeNav = NAV_ITEMS.find((item) => item.id === activeSection) || NAV_ITEMS[0];

  const handleSelectSection = (section: NavSectionId) => {
    setActiveSection(section);
    setMobileMenuOpen(false);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleImportExcelResult = (result: ExcelImportResult) => {
    setContacts(result.contacts);
    setExcelSourceName(result.fileName);
    if (result.importedConfig) {
      setConfig((prev) => ({ ...prev, ...result.importedConfig }));
    }
  };

  const handleApplyWordTemplate = (emailHtml: string, meta: WordTemplateMeta) => {
    setConfig((prev) => ({ ...prev, Corpo_HTML: emailHtml }));
    setWordTemplate(meta);
  };

  const handleAddContact = (name: string, email: string) => {
    const nextNum =
      contacts.reduce((max, c) => {
        const parsed = parseInt(c.ID_Contato.replace(/\D/g, ''), 10);
        return Number.isNaN(parsed) ? max : Math.max(max, parsed);
      }, 0) + 1;
    const nextId = `P${String(nextNum).padStart(3, '0')}`;
    setContacts((prev) => [
      ...prev,
      {
        ID_Contato: nextId,
        Nome: name,
        Email: email,
        Status: 'Pending',
        Data_Envio: '',
      },
    ]);
  };

  const handleUpdateContactStatus = (id: string, status: ContactStatus) => {
    setContacts((prev) =>
      prev.map((c) => (c.ID_Contato === id ? { ...c, Status: status } : c))
    );
  };

  const handleDeleteContact = (id: string) => {
    setContacts((prev) => prev.filter((c) => c.ID_Contato !== id));
  };

  const handleResetAllPending = () => {
    setContacts((prev) => prev.map((c) => ({ ...c, Status: 'Pending' })));
  };

  const handleClearContacts = () => {
    setContacts([]);
    setExcelSourceName(null);
  };

  const handleClearWordTemplate = () => {
    setWordTemplate(null);
    setConfig((prev) => ({ ...prev, Corpo_HTML: '' }));
  };

  const handleApplyDirectSendResults = (
    results: { id: string; status: ContactStatus; timestamp: string }[]
  ) => {
    const resultMap = new Map(results.map((r) => [r.id, r]));
    setContacts((prev) =>
      prev.map((c) => {
        const res = resultMap.get(c.ID_Contato);
        if (!res) return c;
        return { ...c, Status: res.status, Data_Envio: res.timestamp };
      })
    );
  };

  const handleExportSampleExcel = () => {
    exportSamplePartnersXlsx(contacts, config);
  };

  return (
    <div className="min-h-screen flex bg-slate-50 text-slate-900">
      {/* Desktop Sidebar */}
      <aside className="hidden lg:flex lg:flex-col w-60 shrink-0 bg-white border-r border-slate-200 sticky top-0 h-screen">
        <div className="px-5 py-4 border-b border-slate-200">
          <div className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
            Partner Newsletter
          </div>
          <div className="text-xs text-slate-500 mt-0.5">Microsoft 365 Outlook</div>
        </div>

        <nav aria-label="Primary navigation" className="flex-1 p-3 space-y-1">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeSection === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleSelectSection(item.id)}
                className={`w-full flex items-center gap-3 px-3 py-2.5 text-sm rounded-md transition-colors text-left whitespace-nowrap cursor-pointer ${
                  isActive
                    ? 'bg-[#EFF6FC] text-[#0F6CBD] font-semibold'
                    : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900 font-medium'
                }`}
              >
                <Icon className="w-4 h-4 shrink-0" />
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-200 text-xs text-slate-500 space-y-1">
          <div className="flex items-center justify-between gap-2">
            <span>Campaign</span>
            <span className="font-mono text-slate-900 font-medium truncate">
              {config.Campanha || '—'}
            </span>
          </div>
          <div className="flex items-center justify-between gap-2">
            <span>Partners</span>
            <span className="font-mono tabular-nums text-slate-900">{contacts.length}</span>
          </div>
        </div>
      </aside>

      {/* Mobile Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-40 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
            aria-hidden="true"
          />
          <aside className="relative z-50 w-64 max-w-[85vw] bg-white h-full flex flex-col border-r border-slate-200">
            <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200">
              <span className="text-base font-bold text-slate-900">Partner Newsletter</span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="Close navigation"
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <nav className="flex-1 p-3 space-y-1">
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const isActive = activeSection === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => handleSelectSection(item.id)}
                    className={`w-full flex items-center gap-3 px-3 py-3 text-sm rounded-md transition-colors text-left cursor-pointer ${
                      isActive
                        ? 'bg-[#EFF6FC] text-[#0F6CBD] font-semibold'
                        : 'text-slate-700 hover:bg-slate-100 font-medium'
                    }`}
                  >
                    <Icon className="w-4 h-4 shrink-0" />
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </nav>
          </aside>
        </div>
      )}

      {/* Main Column */}
      <div className="flex-1 min-w-0 flex flex-col">
        <header className="sticky top-0 z-30 bg-white/95 backdrop-blur-xs border-b border-slate-200 px-4 sm:px-6 lg:px-8 h-14 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Open navigation"
              className="lg:hidden p-2 -ml-2 text-slate-600 hover:text-slate-900 rounded-md cursor-pointer"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-xs sm:text-sm min-w-0">
              <span className="text-slate-400 whitespace-nowrap hidden sm:inline">
                Partner Newsletter
              </span>
              <span className="text-slate-300 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <span className="font-semibold text-slate-900 truncate">
                {activeNav.breadcrumb}
              </span>
            </div>
          </div>

          <button
            type="button"
            onClick={handleExportSampleExcel}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium text-white bg-[#0F6CBD] hover:bg-[#115EA3] rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Download Partner Excel (.xlsx)</span>
          </button>
        </header>

        <main className="flex-1 w-full max-w-[1200px] mx-auto px-4 sm:px-6 lg:px-8 py-8">
          {activeSection === 'dispatch' && (
            <PartnerDispatchSection
              contacts={contacts}
              config={config}
              wordTemplate={wordTemplate}
              excelSourceName={excelSourceName}
              onImportExcelResult={handleImportExcelResult}
              onApplyWordTemplate={handleApplyWordTemplate}
              onUpdateConfig={setConfig}
              onAddContact={handleAddContact}
              onUpdateContactStatus={handleUpdateContactStatus}
              onDeleteContact={handleDeleteContact}
              onResetAllPending={handleResetAllPending}
              onClearContacts={handleClearContacts}
              onClearWordTemplate={handleClearWordTemplate}
              onApplyDirectSendResults={handleApplyDirectSendResults}
              onNavigate={handleSelectSection}
            />
          )}

          {activeSection === 'dashboard' && (
            <AnalyticsDashboardSection onNavigate={handleSelectSection} />
          )}
        </main>
      </div>
    </div>
  );
}
