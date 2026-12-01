import React, { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, Copy, Plus, X } from 'lucide-react';
import { ParagraphBlock } from '../types/document';
import { paragraphPlainText } from '../utils/documentHelpers';
import { createId } from '../utils/id';
import { useDocumentStore } from '../store/documentStore';

interface TargetOption {
  id: string; // `${sectionId}::${afterBlockId || ''}`
  label: string;
  sectionId: string;
  afterBlockId?: string;
}

export const QuickAddPanel: React.FC = () => {
  const { doc, mutateRaw, addSection, duplicateBlock, deleteBlock, moveBlock } = useDocumentStore();
  const [selectedTarget, setSelectedTarget] = useState<string>('');
  const [position, setPosition] = useState<'end' | 'start'>('end');
  const [bulletText, setBulletText] = useState('');

  const targets = useMemo<TargetOption[]>(() => {
    if (!doc) return [];
    const list: TargetOption[] = [];
    for (const sec of doc.sections) {
      if (sec.isHeaderGroup) continue;
      const roleBlocks = sec.blocks.filter(
        (b): b is ParagraphBlock =>
          b.kind === 'paragraph' && (b.role === 'role' || Boolean(b.style.tabStops?.length))
      );
      if (roleBlocks.length > 0) {
        for (const rb of roleBlocks) {
          const roleTitle = paragraphPlainText(rb).split('\t')[0].trim().slice(0, 34);
          list.push({
            id: `${sec.id}::${rb.id}`,
            label: `${sec.title.toUpperCase()} › ${roleTitle || 'Entry'}`,
            sectionId: sec.id,
            afterBlockId: rb.id,
          });
        }
      } else {
        list.push({
          id: `${sec.id}::`,
          label: sec.title.toUpperCase(),
          sectionId: sec.id,
        });
      }
    }
    return list;
  }, [doc]);

  const activeTarget = targets.find((t) => t.id === selectedTarget) || targets[0];

  const techSkillsSection = useMemo(() => {
    if (!doc) return null;
    return (
      doc.sections.find((s) => /skill|competenc|technolog/i.test(s.title)) || null
    );
  }, [doc]);

  const skillRows = useMemo(() => {
    if (!techSkillsSection) return [];
    return techSkillsSection.blocks.filter((b): b is ParagraphBlock => b.kind === 'paragraph');
  }, [techSkillsSection]);

  if (!doc) return null;

  const handleAddBullets = () => {
    if (!activeTarget) return;
    const lines = bulletText
      .split(/\r?\n/)
      .map((l) => l.replace(/^\s*(?:[•·▪●◦‣\-–—*]|\d+[.)])\s*/, '').trim())
      .filter(Boolean);
    if (lines.length === 0) return;

    mutateRaw((draft) => {
      const sec = draft.sections.find((s) => s.id === activeTarget.sectionId);
      if (!sec) return;
      const d = draft.defaults;
      const newBullets: ParagraphBlock[] = lines.map((line) => ({
        id: createId('p'),
        kind: 'paragraph',
        role: 'bullet',
        style: {
          listType: 'bullet',
          indentLeftPt: 18,
          indentHangingPt: 11,
          spaceAfterPt: 2.5,
          lineHeight: d.lineHeight,
        },
        runs: [
          {
            id: createId('run'),
            kind: 'text',
            text: line,
            style: { fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color },
          },
        ],
      }));

      if (activeTarget.afterBlockId) {
        const roleIdx = sec.blocks.findIndex((b) => b.id === activeTarget.afterBlockId);
        if (roleIdx >= 0) {
          if (position === 'start') {
            sec.blocks.splice(roleIdx + 1, 0, ...newBullets);
            return;
          }
          // Find end of this role (before next role/divider)
          let insertIdx = roleIdx + 1;
          while (insertIdx < sec.blocks.length) {
            const blk = sec.blocks[insertIdx];
            if (blk.kind === 'divider' || blk.kind === 'pageBreak') break;
            if (blk.kind === 'paragraph' && (blk.role === 'role' || blk.style.tabStops?.length)) break;
            insertIdx++;
          }
          sec.blocks.splice(insertIdx, 0, ...newBullets);
          return;
        }
      }

      if (position === 'start') {
        const firstNonDiv = sec.blocks.findIndex((b) => b.kind !== 'divider');
        sec.blocks.splice(firstNonDiv >= 0 ? firstNonDiv : 0, 0, ...newBullets);
      } else {
        sec.blocks.push(...newBullets);
      }
    }, true);

    setBulletText('');
  };

  const splitCategoryAndSkills = (p: ParagraphBlock): { category: string; skills: string } => {
    const full = paragraphPlainText(p).trim();
    const colonIdx = full.indexOf(':');
    if (colonIdx > 0 && colonIdx < 50) {
      return {
        category: full.slice(0, colonIdx + 1).trim(),
        skills: full.slice(colonIdx + 1).trim(),
      };
    }
    return { category: '', skills: full };
  };

  const updateSkillRow = (blockId: string, category: string, skills: string) => {
    mutateRaw((draft) => {
      for (const sec of draft.sections) {
        const blk = sec.blocks.find((b) => b.id === blockId);
        if (blk && blk.kind === 'paragraph') {
          const d = draft.defaults;
          const cleanCat = category.trim();
          const catWithColon = cleanCat ? (cleanCat.endsWith(':') ? `${cleanCat} ` : `${cleanCat}: `) : '';
          blk.runs = [
            ...(catWithColon
              ? [
                  {
                    id: createId('run'),
                    kind: 'text' as const,
                    text: catWithColon,
                    style: { bold: true, fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color },
                  },
                ]
              : []),
            {
              id: createId('run'),
              kind: 'text' as const,
              text: skills,
              style: { fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color },
            },
          ];
          return;
        }
      }
    });
  };

  const addSkillRow = () => {
    if (!techSkillsSection) {
      addSection('Technical Skills');
      return;
    }
    mutateRaw((draft) => {
      const sec = draft.sections.find((s) => s.id === techSkillsSection.id);
      if (!sec) return;
      const d = draft.defaults;
      sec.blocks.push({
        id: createId('p'),
        kind: 'paragraph',
        role: 'skill',
        style: { spaceAfterPt: 3 },
        runs: [
          {
            id: createId('run'),
            kind: 'text',
            text: 'Category: ',
            style: { bold: true, fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color },
          },
          {
            id: createId('run'),
            kind: 'text',
            text: 'Skill 1, Skill 2, Skill 3',
            style: { fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color },
          },
        ],
      });
    }, true);
  };

  return (
    <div className="inspector-stack">
      {/* Quick Add Bullets */}
      <div className="quick-add-card">
        <div className="quick-add-title">QUICK ADD BULLETS</div>
        <div className="quick-add-controls">
          <select
            value={activeTarget?.id || ''}
            onChange={(e) => setSelectedTarget(e.target.value)}
            title="Target section or role"
          >
            {targets.map((t) => (
              <option key={t.id} value={t.id}>
                {t.label}
              </option>
            ))}
          </select>
          <select
            value={position}
            onChange={(e) => setPosition(e.target.value as 'end' | 'start')}
            title="Insert position"
          >
            <option value="end">Add at the end</option>
            <option value="start">Add at the start</option>
          </select>
        </div>

        <textarea
          rows={4}
          value={bulletText}
          onChange={(e) => setBulletText(e.target.value)}
          placeholder="Paste bullets – one per line (•, -, 1. are stripped automatically)"
        />

        <button type="button" className="quick-add-btn" onClick={handleAddBullets}>
          Add to this role
        </button>
      </div>

      {/* Structured Technical Skills */}
      <div className="inspector-group">
        <div className="group-title-row">
          <span className="group-title">TECHNICAL SKILLS</span>
          <button type="button" className="btn secondary xs" onClick={addSkillRow}>
            <Plus size={12} /> Add Row
          </button>
        </div>

        {skillRows.length === 0 ? (
          <div className="empty-box">
            No Technical Skills rows found. Click "Add Row" to create one.
          </div>
        ) : (
          <div className="skills-cards-list">
            {skillRows.map((row) => {
              const { category, skills } = splitCategoryAndSkills(row);
              return (
                <div key={row.id} className="skill-card">
                  <div className="skill-card-inputs">
                    <textarea
                      rows={2}
                      className="skill-cat-input"
                      value={category}
                      placeholder="Category:"
                      onChange={(e) => updateSkillRow(row.id, e.target.value, skills)}
                    />
                    <textarea
                      rows={3}
                      className="skill-val-input"
                      value={skills}
                      placeholder="Skills list..."
                      onChange={(e) => updateSkillRow(row.id, category, e.target.value)}
                    />
                  </div>
                  <div className="skill-card-actions">
                    <button
                      type="button"
                      onClick={() => techSkillsSection && moveBlock(techSkillsSection.id, row.id, -1)}
                      title="Move up"
                    >
                      <ArrowUp size={12} />
                    </button>
                    <button
                      type="button"
                      onClick={() => techSkillsSection && moveBlock(techSkillsSection.id, row.id, 1)}
                      title="Move down"
                    >
                      <ArrowDown size={12} />
                    </button>
                    <button
                      type="button"
                      onClick={() => duplicateBlock(row.id)}
                      title="Duplicate row"
                    >
                      <Copy size={12} />
                    </button>
                    <button
                      type="button"
                      className="danger"
                      onClick={() => deleteBlock(row.id)}
                      title="Delete row"
                    >
                      <X size={12} />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
};
