import React, { useEffect, useRef, useState } from 'react';
import { Plus, Sparkles, X } from 'lucide-react';
import type { HostApp, SkillDefinition } from '../types/geminiAgent';

interface SkillsModalProps {
  open: boolean;
  skills: SkillDefinition[];
  canAuthorSkills?: boolean;
  onClose: () => void;
  onSelectSkill: (skill: SkillDefinition) => void;
  onCreateSkill: (skill: {
    name: string;
    title: string;
    category: string;
    apps: HostApp[];
    scope?: 'org' | 'personal';
    description: string;
    instructions: string;
  }) => Promise<void>;
  onDeleteSkill?: (skillName: string) => Promise<void>;
}

const ALL_APPS: HostApp[] = ['excel', 'powerpoint', 'word', 'outlook'];

export const SkillsModal: React.FC<SkillsModalProps> = ({
  open,
  skills,
  canAuthorSkills = true,
  onClose,
  onSelectSkill,
  onCreateSkill,
  onDeleteSkill,
}) => {
  const ref = useRef<HTMLDialogElement>(null);
  const [tab, setTab] = useState<'browse' | 'create'>('browse');
  const [name, setName] = useState('');
  const [title, setTitle] = useState('');
  const [description, setDescription] = useState('');
  const [instructions, setInstructions] = useState('');
  const [scope, setScope] = useState<'personal' | 'org'>('personal');
  const [apps, setApps] = useState<HostApp[]>(['excel', 'powerpoint', 'word', 'outlook']);
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    const dlg = ref.current;
    if (!dlg) return;
    if (open && !dlg.open) dlg.showModal();
    if (!open && dlg.open) dlg.close();
  }, [open]);

  const toggleApp = (a: HostApp) => {
    setApps((prev) => (prev.includes(a) ? (prev.length > 1 ? prev.filter((x) => x !== a) : prev) : [...prev, a]));
  };

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!title.trim() || !instructions.trim()) return;
    setSaving(true);
    try {
      await onCreateSkill({
        name: name.trim() || title.toLowerCase().replace(/[^a-z0-9]+/g, '-'),
        title: title.trim(),
        category: scope === 'personal' ? 'Personal Workflow Skill' : 'Team Custom Skill',
        apps,
        scope,
        description: description.trim() || `Reusable GeminiAgent workflow for ${apps.join(', ')}.`,
        instructions: instructions.trim(),
      });
      setName('');
      setTitle('');
      setDescription('');
      setInstructions('');
      setTab('browse');
    } finally {
      setSaving(false);
    }
  };

  return (
    <dialog
      ref={ref}
      className="gemini-agent-dialog"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onClick={(e) => {
        if (e.target === ref.current) onClose();
      }}
    >
      <div className="dialog-inner">
        <header className="dialog-header">
          <div>
            <h2 style={{ margin: 0, fontSize: 15.5, display: 'flex', alignItems: 'center', gap: 7 }}>
              <Sparkles size={16} color="var(--gemini-agent-blue)" aria-hidden="true" />
              GeminiAgent Skills Registry (<code>SKILL.md</code>)
            </h2>
            <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
              Turn workflows into portable skills usable identically across Excel, PowerPoint, Word, and Outlook.
            </div>
          </div>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="Close Skills dialog">
            <X size={16} />
          </button>
        </header>

        <div style={{ display: 'flex', gap: 8, padding: '10px 18px 0', borderBottom: '1px solid var(--border-subtle)' }}>
          <button
            type="button"
            className={`btn btn-sm ${tab === 'browse' ? 'btn-primary' : 'btn-ghost'}`}
            style={{ borderBottomLeftRadius: 0, borderBottomRightRadius: 0 }}
            onClick={() => setTab('browse')}
          >
            Installed Skills ({skills.length})
          </button>
          {canAuthorSkills && (
            <button
              type="button"
              className={`btn btn-sm ${tab === 'create' ? 'btn-primary' : 'btn-ghost'}`}
              style={{ borderBottomLeftRadius: 0, borderBottomRightRadius: 0 }}
              onClick={() => setTab('create')}
            >
              <Plus size={13} aria-hidden="true" /> Save Workflow as Skill
            </button>
          )}
        </div>

        <div className="dialog-body">
          {tab === 'browse' ? (
            skills.map((sk) => (
              <article
                key={sk.name}
                style={{
                  padding: 12,
                  borderRadius: 10,
                  border: '1px solid var(--border-subtle)',
                  background: 'var(--bg-subtle)',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 6,
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                    <code style={{ fontWeight: 700, color: 'var(--gemini-agent-blue)' }}>{sk.slash_command}</code>
                    <strong style={{ fontSize: 13 }}>{sk.title}</strong>
                    <span className="badge badge-teal">{sk.category}</span>
                    {sk.is_custom && (
                      <span className="badge badge-geminiAgent">
                        {sk.scope === 'personal' ? 'Personal' : 'Org'}
                      </span>
                    )}
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                    {sk.is_custom && canAuthorSkills && onDeleteSkill && (
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        aria-label={`Delete skill ${sk.title}`}
                        onClick={() => onDeleteSkill(sk.name)}
                      >
                        Delete
                      </button>
                    )}
                    <button
                      type="button"
                      className="btn btn-primary btn-sm"
                      onClick={() => {
                        onSelectSkill(sk);
                        onClose();
                      }}
                    >
                      Use Skill
                    </button>
                  </div>
                </div>
                <div style={{ fontSize: 12, color: 'var(--text-secondary)' }}>{sk.description}</div>
                <div style={{ display: 'flex', gap: 5, flexWrap: 'wrap' }}>
                  {sk.apps.map((a) => (
                    <span key={a} className={`badge badge-${a}`}>
                      {a}
                    </span>
                  ))}
                </div>
              </article>
            ))
          ) : (
            <form onSubmit={handleSave} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div className="form-field">
                <label htmlFor="skill-title">Skill Title</label>
                <input
                  id="skill-title"
                  className="form-input"
                  placeholder="e.g., Land Value 5x5 Sensitivity Matrix"
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  required
                />
              </div>
              <div className="form-field">
                <label htmlFor="skill-slug">Slash Command Slug (optional)</label>
                <input
                  id="skill-slug"
                  className="form-input"
                  placeholder="e.g., land-sensitivity-5x5"
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                />
              </div>
              <div className="form-field">
                <label htmlFor="skill-scope">Skill Scope</label>
                <select
                  id="skill-scope"
                  className="form-input"
                  value={scope}
                  onChange={(e) => setScope(e.target.value as 'personal' | 'org')}
                >
                  <option value="personal">Personal Skill (visible only to you — no admin rights needed)</option>
                  <option value="org">Organization Skill (shared across firm — requires admin rights)</option>
                </select>
              </div>
              <div className="form-field">
                <label>Enabled Microsoft 365 Apps</label>
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {ALL_APPS.map((a) => (
                    <button
                      key={a}
                      type="button"
                      className={`btn btn-sm ${apps.includes(a) ? 'btn-primary' : ''}`}
                      onClick={() => toggleApp(a)}
                    >
                      {a.toUpperCase()}
                    </button>
                  ))}
                </div>
              </div>
              <div className="form-field">
                <label htmlFor="skill-desc">Short Description</label>
                <input
                  id="skill-desc"
                  className="form-input"
                  placeholder="What does this workflow automate across M365?"
                  value={description}
                  onChange={(e) => setDescription(e.target.value)}
                />
              </div>
              <div className="form-field">
                <label htmlFor="skill-body">Procedural Instructions (saved as portable SKILL.md)</label>
                <textarea
                  id="skill-body"
                  className="form-input"
                  rows={5}
                  placeholder="1. Always check active Excel formulas before editing...&#10;2. Preserve corporate heading styles..."
                  value={instructions}
                  onChange={(e) => setInstructions(e.target.value)}
                  required
                />
              </div>
              <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                <button type="submit" className="btn btn-primary" disabled={saving}>
                  {saving ? 'Saving SKILL.md…' : 'Save Skill Across All Selected Apps'}
                </button>
              </div>
            </form>
          )}
        </div>
      </div>
    </dialog>
  );
};
