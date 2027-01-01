import type React from 'react';
import { useEffect, useState } from 'react';
import {
  BookOpen,
  FileText,
  Headphones,
  Palette,
  Ruler,
  Table2,
} from 'lucide-react';
import type { TutorialTargetTab } from '../data/tutorialChapters';
import { type GuideTopicId, PptaGuideView } from './PptaGuideView';
import type { ToolHubId } from './ToolsHubView';
import { type TutorialAudioController, TutorialView } from './TutorialView';

interface GuideHubViewProps {
  audio: TutorialAudioController;
  onJumpToFeature: (tab: TutorialTargetTab) => void;
  defaultSubView?: 'guide' | 'tutorial';
  defaultTopic?: GuideTopicId;
  onOpenTool?: (tool: ToolHubId) => void;
}

type HubTopicId = 'format' | 'covers' | 'numbers' | 'tables-citations' | 'tutorial';

const TOPIC_GROUPS: {
  groupLabel: string;
  items: { id: HubTopicId; label: string; icon: React.ReactNode }[];
}[] = [
  {
    groupLabel: 'Panduan Penulisan',
    items: [
      { id: 'format', label: 'Tata Letak & Tipografi', icon: <Ruler className="h-4 w-4" /> },
      { id: 'covers', label: 'Warna Sampul Fakultas', icon: <Palette className="h-4 w-4" /> },
      { id: 'numbers', label: 'Kaidah Angka & Satuan', icon: <FileText className="h-4 w-4" /> },
      {
        id: 'tables-citations',
        label: 'Tabel, Gambar, & Sitasi',
        icon: <Table2 className="h-4 w-4" />,
      },
    ],
  },
  {
    groupLabel: 'Tutorial',
    items: [
      { id: 'tutorial', label: 'Video & Audio Panduan', icon: <Headphones className="h-4 w-4" /> },
    ],
  },
];

export const GuideHubView: React.FC<GuideHubViewProps> = ({
  audio,
  onJumpToFeature,
  defaultSubView = 'guide',
  defaultTopic,
  onOpenTool,
}) => {
  const [topic, setTopic] = useState<HubTopicId>(
    defaultSubView === 'tutorial'
      ? 'tutorial'
      : defaultTopic === 'covers' ||
          defaultTopic === 'numbers' ||
          defaultTopic === 'tables-citations'
        ? defaultTopic
        : 'format',
  );

  useEffect(() => {
    if (defaultSubView === 'tutorial') {
      setTopic('tutorial');
    } else if (
      defaultTopic === 'format' ||
      defaultTopic === 'covers' ||
      defaultTopic === 'numbers' ||
      defaultTopic === 'tables-citations'
    ) {
      setTopic(defaultTopic);
    }
  }, [defaultSubView, defaultTopic]);

  return (
    <div className="flex flex-col gap-5 lg:flex-row lg:items-start">
      {/* Mobile Compact Topic Selector */}
      <div className="lg:hidden">
        <label htmlFor="guide-mobile-topic" className="mb-1.5 flex items-center gap-1.5 text-[12px] font-semibold text-slate-600">
          <BookOpen className="h-3.5 w-3.5 text-[#0B2545]" />
          Pilih Topik Panduan
        </label>
        <select
          id="guide-mobile-topic"
          value={topic}
          onChange={(e) => setTopic(e.target.value as HubTopicId)}
          className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-[13px] font-semibold text-slate-800 shadow-[0_1px_2px_rgba(15,23,42,0.03)] focus:border-[#0B2545] focus:outline-none"
        >
          {TOPIC_GROUPS.map((group) => (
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

      {/* Desktop Left Documentation Navigation */}
      <aside className="hidden w-60 shrink-0 lg:sticky lg:top-[72px] lg:block">
        <nav
          aria-label="Navigasi panduan PPTA"
          className="space-y-5 rounded-2xl border border-[#1b1e23]/10 bg-white p-3.5"
        >
          {TOPIC_GROUPS.map((group, gi) => (
            <div key={group.groupLabel} className={gi > 0 ? 'border-t border-[#1b1e23]/[0.08] pt-4' : ''}>
              <div className="mb-1.5 px-2.5 text-[11.5px] font-semibold text-[#4c5056]/80">
                {group.groupLabel}
              </div>
              <ul className="space-y-0.5">
                {group.items.map((item) => {
                  const active = topic === item.id;
                  return (
                    <li key={item.id}>
                      <button
                        type="button"
                        aria-current={active ? 'page' : undefined}
                        onClick={() => setTopic(item.id)}
                        className={`flex w-full items-center gap-2.5 rounded-xl px-2.5 py-2 text-left text-[13px] transition ${
                          active
                            ? 'bg-[#0b2545] font-medium text-white'
                            : 'font-medium text-[#4c5056] hover:bg-[#ebf0f7]/80 hover:text-[#1b1e23]'
                        }`}
                      >
                        <span className={active ? 'text-white' : 'text-[#4c5056]/70'}>
                          {item.icon}
                        </span>
                        <span className="truncate">{item.label}</span>
                      </button>
                    </li>
                  );
                })}
              </ul>
            </div>
          ))}
        </nav>
      </aside>

      {/* Focused Right Content Pane */}
      <div className="min-w-0 flex-1" key={topic}>
        {topic === 'tutorial' ? (
          <TutorialView audio={audio} onJumpToFeature={onJumpToFeature} />
        ) : (
          <PptaGuideView
            topic={topic}
            onNavigateTopic={(nextTopic) => {
              if (
                nextTopic === 'tool-eyd' ||
                nextTopic === 'tool-si' ||
                nextTopic === 'tool-dpi' ||
                nextTopic === 'tool-citation' ||
                nextTopic === 'tool-trl'
              ) {
                onOpenTool?.(nextTopic);
              } else {
                setTopic(nextTopic);
              }
            }}
          />
        )}
      </div>
    </div>
  );
};
