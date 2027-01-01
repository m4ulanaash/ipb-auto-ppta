import type React from 'react';
import { useEffect, useState } from 'react';
import {
  Calculator,
  FileText,
  FlaskConical,
  Image,
  Quote,
  SpellCheck2,
  Table2,
  Wrench,
} from 'lucide-react';
import { AbstractTableStudioView } from './AbstractTableStudioView';
import { type GuideTopicId, PptaGuideView } from './PptaGuideView';

export type ToolHubId =
  | 'abstract'
  | 'table'
  | 'tool-eyd'
  | 'tool-si'
  | 'tool-dpi'
  | 'tool-citation'
  | 'tool-trl';

interface ToolsHubViewProps {
  defaultTool?: ToolHubId;
  onApplyAbstractToTemplate?: (payload: {
    titleId?: string;
    titleEn?: string;
    abstractId?: string;
    keywordsId?: string;
    highlightsId?: string[];
    abstractEn?: string;
    keywordsEn?: string;
    highlightsEn?: string[];
  }) => void;
  onOpenGuideTopic?: (topic: GuideTopicId) => void;
}

const TOOL_GROUPS: {
  groupLabel: string;
  items: { id: ToolHubId; label: string; icon: React.ReactNode }[];
}[] = [
  {
    groupLabel: 'Penyusun Konten',
    items: [
      { id: 'abstract', label: 'Penyusun Abstrak', icon: <FileText className="h-4 w-4" /> },
      { id: 'table', label: 'Penyusun Tabel', icon: <Table2 className="h-4 w-4" /> },
    ],
  },
  {
    groupLabel: 'Pemeriksa & Format',
    items: [
      { id: 'tool-eyd', label: 'Cek Ejaan & EYD V', icon: <SpellCheck2 className="h-4 w-4" /> },
      { id: 'tool-si', label: 'Uji Angka & Satuan', icon: <FlaskConical className="h-4 w-4" /> },
      { id: 'tool-dpi', label: 'Pemeriksa Resolusi Gambar', icon: <Image className="h-4 w-4" /> },
      { id: 'tool-citation', label: 'Format Sitasi & Penerbit', icon: <Quote className="h-4 w-4" /> },
      { id: 'tool-trl', label: 'Penilaian TKT (Prototipe)', icon: <Calculator className="h-4 w-4" /> },
    ],
  },
];

export const ToolsHubView: React.FC<ToolsHubViewProps> = ({
  defaultTool = 'abstract',
  onApplyAbstractToTemplate,
  onOpenGuideTopic,
}) => {
  const [activeTool, setActiveTool] = useState<ToolHubId>(defaultTool);

  useEffect(() => {
    setActiveTool(defaultTool);
  }, [defaultTool]);

  return (
    <div className="flex flex-col gap-5 lg:flex-row lg:items-start">
      {/* Mobile Compact Tool Selector */}
      <div className="lg:hidden">
        <label htmlFor="tools-mobile-select" className="mb-1.5 flex items-center gap-1.5 text-[12px] font-semibold text-slate-600">
          <Wrench className="h-3.5 w-3.5 text-[#0B2545]" />
          Pilih Alat Bantu
        </label>
        <select
          id="tools-mobile-select"
          value={activeTool}
          onChange={(e) => setActiveTool(e.target.value as ToolHubId)}
          className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-[13px] font-semibold text-slate-800 shadow-[0_1px_2px_rgba(15,23,42,0.03)] focus:border-[#0B2545] focus:outline-none"
        >
          {TOOL_GROUPS.map((group) => (
            <optgroup key={group.groupLabel} label={group.groupLabel}>
              {group.items.map((item) => (
                <option key={item.id} value={item.id}>
                  {item.label}
                </option>
              ))}
            </optgroup>
          ))}
        </select>
      </div>

      {/* Desktop Left Navigation */}
      <aside className="hidden w-[252px] shrink-0 lg:sticky lg:top-[72px] lg:block">
        <nav
          aria-label="Navigasi alat bantu"
          className="space-y-5 rounded-2xl border border-[#1b1e23]/10 bg-white p-3.5"
        >
          {TOOL_GROUPS.map((group, gi) => (
            <div key={group.groupLabel} className={gi > 0 ? 'border-t border-[#1b1e23]/[0.08] pt-4' : ''}>
              <div className="mb-1.5 px-2.5 text-[11.5px] font-semibold text-[#4c5056]/80">
                {group.groupLabel}
              </div>
              <ul className="space-y-0.5">
                {group.items.map((item) => {
                  const active = activeTool === item.id;
                  return (
                    <li key={item.id}>
                      <button
                        type="button"
                        aria-current={active ? 'page' : undefined}
                        onClick={() => setActiveTool(item.id)}
                        className={`flex w-full items-center gap-2.5 rounded-xl px-2.5 py-2 text-left text-[13px] transition ${
                          active
                            ? 'bg-[#0b2545] font-medium text-white'
                            : 'font-medium text-[#4c5056] hover:bg-[#ebf0f7]/80 hover:text-[#1b1e23]'
                        }`}
                      >
                        <span className={active ? 'text-white' : 'text-[#4c5056]/70'}>
                          {item.icon}
                        </span>
                        <span className="leading-snug">{item.label}</span>
                      </button>
                    </li>
                  );
                })}
              </ul>
            </div>
          ))}
        </nav>
      </aside>

      {/* Focused Right Workspace */}
      <div className="min-w-0 flex-1" key={activeTool}>
        {activeTool === 'abstract' || activeTool === 'table' ? (
          <AbstractTableStudioView
            forcedMode={activeTool}
            onApplyAbstractToTemplate={onApplyAbstractToTemplate}
          />
        ) : (
          <PptaGuideView
            topic={activeTool}
            onNavigateTopic={(nextTopic) => {
              if (
                nextTopic === 'tool-eyd' ||
                nextTopic === 'tool-si' ||
                nextTopic === 'tool-dpi' ||
                nextTopic === 'tool-citation' ||
                nextTopic === 'tool-trl'
              ) {
                setActiveTool(nextTopic);
              } else if (onOpenGuideTopic) {
                onOpenGuideTopic(nextTopic);
              }
            }}
          />
        )}
      </div>
    </div>
  );
};
