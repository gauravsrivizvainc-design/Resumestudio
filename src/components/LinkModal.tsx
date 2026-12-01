import React, { useEffect, useState } from 'react';
import { Globe, Link2, Mail, Phone, Trash2, X } from 'lucide-react';
import { formatHyperlinkHref } from '../utils/documentHelpers';

interface LinkModalProps {
  isOpen: boolean;
  initialUrl?: string;
  initialText?: string;
  isEditingExisting?: boolean;
  onSave: (url: string, displayText?: string) => void;
  onRemove?: () => void;
  onClose: () => void;
}

type LinkKind = 'web' | 'linkedin' | 'github' | 'email' | 'phone';

export const LinkModal: React.FC<LinkModalProps> = ({
  isOpen,
  initialUrl = '',
  initialText = '',
  isEditingExisting = false,
  onSave,
  onRemove,
  onClose,
}) => {
  const [kind, setKind] = useState<LinkKind>('web');
  const [url, setUrl] = useState(initialUrl);
  const [text, setText] = useState(initialText);

  useEffect(() => {
    if (!isOpen) return;
    setUrl(initialUrl);
    setText(initialText);
    const low = initialUrl.toLowerCase();
    if (low.startsWith('mailto:')) setKind('email');
    else if (low.startsWith('tel:')) setKind('phone');
    else if (low.includes('linkedin.com')) setKind('linkedin');
    else if (low.includes('github.com')) setKind('github');
    else setKind('web');
  }, [isOpen, initialUrl, initialText]);

  if (!isOpen) return null;

  const placeholderMap: Record<LinkKind, string> = {
    web: 'https://yourportfolio.com',
    linkedin: 'https://linkedin.com/in/username',
    github: 'https://github.com/username',
    email: 'name@example.com',
    phone: '+1 (555) 123-4567',
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!url.trim()) return;
    let normalized = url.trim();
    if (kind === 'email' && !normalized.startsWith('mailto:')) normalized = `mailto:${normalized}`;
    else if (kind === 'phone' && !normalized.startsWith('tel:')) normalized = `tel:${normalized.replace(/[^\d+]/g, '')}`;
    else normalized = formatHyperlinkHref(normalized);

    onSave(normalized, text.trim() || undefined);
    onClose();
  };

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card" onClick={(e) => e.stopPropagation()} role="dialog" aria-modal="true" aria-label="Manage Hyperlink">
        <div className="modal-header">
          <div className="modal-title">
            <Link2 size={16} />
            <span>{isEditingExisting ? 'Edit Hyperlink' : 'Insert Hyperlink'}</span>
          </div>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="Close">
            <X size={16} />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="modal-body">
          <div className="link-kind-tabs">
            {(
              [
                ['web', 'Website', Globe],
                ['linkedin', 'LinkedIn', Link2],
                ['github', 'GitHub', Link2],
                ['email', 'Email', Mail],
                ['phone', 'Phone', Phone],
              ] as const
            ).map(([k, label, Icon]) => (
              <button
                key={k}
                type="button"
                className={`pill-tab ${kind === k ? 'active' : ''}`}
                onClick={() => setKind(k)}
              >
                <Icon size={12} /> {label}
              </button>
            ))}
          </div>

          <label className="field-label">
            <span>Display Text</span>
            <input
              type="text"
              value={text}
              onChange={(e) => setText(e.target.value)}
              placeholder="Text shown in resume (optional if text selected)"
            />
          </label>

          <label className="field-label">
            <span>{kind === 'email' ? 'Email Address' : kind === 'phone' ? 'Phone Number' : 'Target URL'}</span>
            <input
              type="text"
              value={url}
              onChange={(e) => setUrl(e.target.value)}
              placeholder={placeholderMap[kind]}
              autoFocus
              required
            />
          </label>

          <div className="modal-footer">
            {isEditingExisting && onRemove && (
              <button
                type="button"
                className="btn danger-outline"
                onClick={() => {
                  onRemove();
                  onClose();
                }}
              >
                <Trash2 size={14} /> Remove Link
              </button>
            )}
            <div style={{ marginLeft: 'auto', display: 'flex', gap: '8px' }}>
              <button type="button" className="btn secondary" onClick={onClose}>
                Cancel
              </button>
              <button type="submit" className="btn primary">
                Apply Link
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
