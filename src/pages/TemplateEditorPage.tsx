// Template editor (/templates/new, /templates/:id/edit).
//
// Deliberately separate from Compose: building or editing a template never touches the email
// you are composing (its draft, recipients or attachments), and loading a template into Compose
// never edits the template. The preview uses the same server render as sending.
import { useCallback, useEffect, useMemo, useState, type FormEvent } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { useQuery, useQueryClient } from '@tanstack/react-query';
import { ArrowLeft, Code2, Copy, Loader2, Lock, Save, Send, Type, RefreshCw } from 'lucide-react';
import { toast } from 'sonner';
import { PageBody, PageHeader } from '@/components/AppShell';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { Label } from '@/components/ui/label';
import { Switch } from '@/components/ui/switch';
import { Textarea } from '@/components/ui/textarea';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';
import {
  AlertDialog, AlertDialogAction, AlertDialogCancel, AlertDialogContent, AlertDialogDescription, AlertDialogFooter,
  AlertDialogHeader, AlertDialogTitle,
} from '@/components/ui/alert-dialog';
import { api, ApiClientError, errorMessage } from '@/lib/api';
import { useMySenders, useTemplates } from '@/lib/queries';
import { EmailEditor, HtmlCodeEditor } from '@/editor';
import { EmailPreview } from '@/preview';
import { categoriesOf, primeTemplate } from '@/templates';
import { ThemeCards } from '@/compose/ThemePicker';
import { extractBody, wrapAsDocument } from '@/compose/ComposeStep';
import { CharCounter, Section, Segmented } from '@/compose/ui';
import { placeholdersIn } from '../../shared/text';
import type { EditorMode, RenderRequest, SaveTemplateRequest, Template, ThemeId } from '../../shared/types';

interface Draft {
  name: string;
  category: string;
  subject: string;
  preheader: string;
  editorMode: EditorMode;
  doc: unknown | null;
  html: string;
  textEnabled: boolean;
  text: string;
  theme: ThemeId;
  includeSignature: boolean;
  defaultSenderAccountId: string | null;
}

const BLANK: Draft = {
  name: '', category: '', subject: '', preheader: '', editorMode: 'rich', doc: null, html: '',
  textEnabled: false, text: '', theme: 'heritage', includeSignature: true, defaultSenderAccountId: null,
};

const fromTemplate = (t: Template): Draft => ({
  name: t.name, category: t.category ?? '', subject: t.subject ?? '', preheader: t.preheader ?? '',
  editorMode: t.editorMode, doc: t.docJson ?? null, html: t.html ?? '',
  textEnabled: !!(t.text && t.text.trim()), text: t.text ?? '',
  theme: t.theme, includeSignature: t.includeSignature ?? true, defaultSenderAccountId: t.defaultSenderAccountId,
});

/** What counts as a change (the editor's JSON doc is derived from html, so html stands in for it). */
const fingerprint = (d: Draft) => JSON.stringify({ ...d, doc: undefined, html: d.html.trim() });

/** Placeholder suggestions: common fields plus any {Field} already used in the template. */
const COMMON_FIELDS = ['Name', 'Email'];
const SAMPLE_ROW: Record<string, string> = { Name: 'Dr. A. Rao', Email: 'a.rao@example.com' };

export default function TemplateEditorPage() {
  const { id } = useParams<{ id: string }>();
  const isNew = !id;
  const navigate = useNavigate();
  const qc = useQueryClient();

  const detail = useQuery({
    queryKey: ['template-editor', id],
    queryFn: async () => (await api.get<{ template: Template }>(`/templates/${encodeURIComponent(id!)}`)).template,
    enabled: !isNew,
    staleTime: Infinity,
    retry: false,
  });

  if (!isNew && detail.isLoading) {
    return <div className="grid h-64 place-items-center"><Loader2 className="size-6 animate-spin text-muted-foreground" /></div>;
  }
  if (!isNew && (detail.isError || !detail.data)) {
    const notFound = detail.error instanceof ApiClientError && (detail.error.status === 404 || detail.error.status === 403);
    return (
      <>
        <PageHeader title="Template not found" />
        <PageBody>
          <p className="text-sm text-muted-foreground">
            {notFound ? 'This template does not exist. It may have been deleted.' : `Could not load the template: ${errorMessage(detail.error)}`}
          </p>
          <Button asChild variant="outline" className="mt-4"><Link to="/templates"><ArrowLeft /> Back to templates</Link></Button>
        </PageBody>
      </>
    );
  }
  if (detail.data && !detail.data.isOwner) {
    return <ReadOnlyNotice template={detail.data} onDuplicated={t => { primeTemplate(qc, t); navigate(`/templates/${t.id}/edit`, { replace: true }); }} />;
  }
  return <Editor key={id ?? 'new'} template={detail.data ?? null} />;
}

/** Every template is visible to everyone, but only its creator edits it; others can use or copy it. */
function ReadOnlyNotice({ template, onDuplicated }: { template: Template; onDuplicated: (t: Template) => void }) {
  const [busy, setBusy] = useState(false);
  const qc = useQueryClient();
  async function duplicate() {
    setBusy(true);
    try {
      const { template: copy } = await api.post<{ template: Template }>(`/templates/${template.id}/duplicate`);
      qc.invalidateQueries({ queryKey: ['templates'] });
      toast.success(`Copied to My templates as "${copy.name}". You can edit the copy.`);
      onDuplicated(copy);
    } catch (err) {
      toast.error(errorMessage(err));
    } finally {
      setBusy(false);
    }
  }
  return (
    <>
      <PageHeader title={template.name} description={`Created by ${template.ownerName}`} />
      <PageBody>
        <div className="max-w-xl rounded-lg border bg-card p-6">
          <p className="flex items-center gap-2 font-medium"><Lock className="size-4 text-muted-foreground" /> Created by {template.ownerName}</p>
          <p className="mt-2 text-sm text-muted-foreground">
            Only {template.ownerName} can edit this template. You can use it in Compose as it is, or make your own copy to edit.
          </p>
          <div className="mt-5 flex flex-wrap gap-2">
            <Button onClick={duplicate} disabled={busy}>{busy ? <Loader2 className="animate-spin" /> : <Copy />} Duplicate to My templates</Button>
            <Button asChild variant="outline"><Link to={`/compose?template=${template.id}`}><Send /> Use in Compose</Link></Button>
            <Button asChild variant="ghost"><Link to="/templates"><ArrowLeft /> Back</Link></Button>
          </div>
        </div>
      </PageBody>
    </>
  );
}

function Editor({ template }: { template: Template | null }) {
  const navigate = useNavigate();
  const qc = useQueryClient();
  const sendersQ = useMySenders();
  const senders = sendersQ.data ?? [];
  const templatesQ = useTemplates();
  const categories = useMemo(() => categoriesOf(templatesQ.data), [templatesQ.data]);

  const [saved, setSaved] = useState<Draft>(() => (template ? fromTemplate(template) : BLANK));
  const [draft, setDraft] = useState<Draft>(saved);
  const [editorKey, setEditorKey] = useState(0);
  const [seedHtml, setSeedHtml] = useState<string | null>(() => (template && template.editorMode === 'rich' && !template.docJson ? template.html : null));
  const [templateId, setTemplateId] = useState<string | null>(template?.id ?? null);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [pendingMode, setPendingMode] = useState<EditorMode | null>(null);
  const [confirmLeave, setConfirmLeave] = useState<string | null>(null);
  const [previewSenderId, setPreviewSenderId] = useState<string | null>(null);

  const dirty = fingerprint(draft) !== fingerprint(saved);
  const patch = (p: Partial<Draft>) => setDraft(d => ({ ...d, ...p }));

  // Warn before closing the tab with unsaved changes.
  useEffect(() => {
    if (!dirty) return;
    const onBeforeUnload = (e: BeforeUnloadEvent) => { e.preventDefault(); };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [dirty]);

  // Preview sender: the template's default sender when the user has it, else their first account.
  const previewSender = senders.find(s => s.id === previewSenderId)
    ?? senders.find(s => s.id === draft.defaultSenderAccountId)
    ?? senders[0] ?? null;

  const placeholders = useMemo(
    () => [...new Set([...COMMON_FIELDS, ...placeholdersIn(draft.subject, draft.preheader, draft.html, draft.text)])],
    [draft.subject, draft.preheader, draft.html, draft.text],
  );

  const request: RenderRequest | null = previewSender ? {
    senderAccountId: previewSender.id,
    subject: draft.subject || '(no subject)',
    preheader: draft.preheader,
    editorMode: draft.editorMode,
    bodyHtml: draft.html,
    bodyText: draft.textEnabled ? draft.text : null,
    theme: draft.theme,
    includeSignature: draft.includeSignature,
    row: SAMPLE_ROW,
  } : null;

  const save = useCallback(async () => {
    setError(null);
    if (!draft.name.trim()) { setError('Give the template a name.'); return; }
    const req: SaveTemplateRequest = {
      name: draft.name.trim(),
      category: draft.category.trim() || null,
      subject: draft.subject,
      preheader: draft.preheader,
      editorMode: draft.editorMode,
      docJson: draft.editorMode === 'rich' ? draft.doc : null,
      html: draft.html,
      text: draft.textEnabled && draft.text.trim() ? draft.text : null,
      theme: draft.theme,
      includeSignature: draft.includeSignature,
      defaultSenderAccountId: draft.defaultSenderAccountId,
    };
    setSaving(true);
    try {
      const { template: t } = templateId
        ? await api.put<{ template: Template }>(`/templates/${templateId}`, req)
        : await api.post<{ template: Template }>('/templates', req);
      qc.invalidateQueries({ queryKey: ['templates'] });
      qc.setQueryData(['template-editor', t.id], t);
      primeTemplate(qc, t);
      setSaved(draft);
      toast.success(templateId ? `Saved "${t.name}".` : `Created "${t.name}" in My templates.`);
      if (!templateId) {
        setTemplateId(t.id);
        navigate(`/templates/${t.id}/edit`, { replace: true });
      }
    } catch (err) {
      setError(errorMessage(err));
    } finally {
      setSaving(false);
    }
  }, [draft, templateId, qc, navigate]);

  // Ctrl/Cmd+S saves.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); if (!saving) void save(); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [save, saving]);

  const leave = (to: string) => (dirty ? setConfirmLeave(to) : navigate(to));

  const switchMode = (to: EditorMode) => {
    if (to === draft.editorMode) return;
    if (draft.html.replace(/<[^>]+>/g, '').trim()) setPendingMode(to);
    else applyMode(to);
  };
  const applyMode = (to: EditorMode) => {
    if (to === 'html') {
      patch({ editorMode: 'html', doc: null, html: draft.html.trim() ? wrapAsDocument(draft.html, draft.subject) : '' });
      setSeedHtml(null);
    } else {
      const fragment = extractBody(draft.html);
      patch({ editorMode: 'rich', doc: null, html: fragment });
      setSeedHtml(fragment);
    }
    setEditorKey(k => k + 1);
  };

  function onSubmit(e: FormEvent) { e.preventDefault(); void save(); }

  return (
    <form onSubmit={onSubmit} noValidate>
      <PageHeader
        title={templateId ? `Edit template` : 'New template'}
        description={templateId
          ? <>Changes apply to future uses of <strong className="font-medium text-foreground">{saved.name}</strong>. Emails you are composing are not affected.</>
          : 'Build a reusable email. This does not affect the email you are composing; use the template from Compose when you want to send it.'}
        actions={
          <>
            <Button type="button" variant="ghost" onClick={() => leave('/templates')}><ArrowLeft /> Templates</Button>
            {templateId && (
              <Button type="button" variant="outline" onClick={() => leave(`/compose?template=${templateId}`)}
                title={dirty ? 'Save first to use the latest version' : undefined}>
                <Send /> Use in Compose
              </Button>
            )}
            <Button type="submit" disabled={saving || (!!templateId && !dirty)}>
              {saving ? <Loader2 className="animate-spin" /> : <Save />} {templateId ? (dirty ? 'Save changes' : 'Saved') : 'Create template'}
            </Button>
          </>
        }
      />
      <PageBody>
        {error && <p role="alert" className="mb-4 rounded-md border border-destructive/30 bg-destructive/5 px-3 py-2 text-sm text-destructive">{error}</p>}
        <div className="grid gap-6 lg:grid-cols-[minmax(0,1fr)_minmax(340px,440px)]">
          <div className="min-w-0 space-y-5">
            <Section title="Template details">
              <div className="grid gap-4 sm:grid-cols-2">
                <div className="space-y-2">
                  <Label htmlFor="tpl-name">Name <span className="text-destructive">*</span></Label>
                  <Input id="tpl-name" value={draft.name} maxLength={120} autoFocus={!templateId}
                    placeholder="e.g. Review meeting invitation" onChange={e => patch({ name: e.target.value })} />
                </div>
                <div className="space-y-2">
                  <Label htmlFor="tpl-category">Category (optional)</Label>
                  <Input id="tpl-category" value={draft.category} maxLength={60} list="tpl-categories"
                    placeholder="e.g. Invitations" onChange={e => patch({ category: e.target.value })} />
                  <datalist id="tpl-categories">{categories.map(c => <option key={c} value={c} />)}</datalist>
                </div>
                <div className="space-y-2 sm:col-span-2">
                  <Label htmlFor="tpl-sender">Default sender (optional)</Label>
                  <Select
                    value={draft.defaultSenderAccountId ?? 'none'}
                    onValueChange={v => patch({ defaultSenderAccountId: v === 'none' ? null : v })}
                  >
                    <SelectTrigger id="tpl-sender" className="w-full bg-card"><SelectValue /></SelectTrigger>
                    <SelectContent>
                      <SelectItem value="none">No default: keep whatever is chosen in Compose</SelectItem>
                      {senders.map(s => <SelectItem key={s.id} value={s.id}>{s.displayName} · {s.email}</SelectItem>)}
                    </SelectContent>
                  </Select>
                  <p className="text-xs text-muted-foreground">When this template is used in Compose, this account is picked as the sender.</p>
                </div>
              </div>
            </Section>

            <Section title="Subject and inbox preview">
              <div className="space-y-4">
                <div className="space-y-2">
                  <div className="flex items-baseline justify-between">
                    <Label htmlFor="tpl-subject">Subject</Label>
                    <CharCounter count={draft.subject.length} warnAbove={60} dangerAbove={78} />
                  </div>
                  <Input id="tpl-subject" value={draft.subject} maxLength={300} placeholder="e.g. Invitation: IQAC review meeting for {Name}"
                    onChange={e => patch({ subject: e.target.value })} />
                </div>
                <div className="space-y-2">
                  <div className="flex items-baseline justify-between">
                    <Label htmlFor="tpl-preheader">Preheader (optional)</Label>
                    <CharCounter count={draft.preheader.length} warnAbove={100} warnBelow={draft.preheader ? 40 : undefined} />
                  </div>
                  <Input id="tpl-preheader" value={draft.preheader} maxLength={250} placeholder="One line shown after the subject in the inbox list"
                    onChange={e => patch({ preheader: e.target.value })} />
                </div>
                <p className="text-xs text-muted-foreground">
                  Use fields such as <code className="rounded bg-muted px-1">{'{Name}'}</code> anywhere. They are filled in per recipient when the template is used.
                </p>
              </div>
            </Section>

            <Section
              title="Message"
              description={draft.editorMode === 'rich'
                ? 'Write as you would in a document; the theme styles it like the final email.'
                : 'A complete HTML email document, sent as written (no letterhead).'}
              actions={
                <Segmented<EditorMode>
                  ariaLabel="Editor mode" size="sm" value={draft.editorMode} onChange={switchMode}
                  options={[{ value: 'rich', label: 'Rich text', icon: Type }, { value: 'html', label: 'HTML', icon: Code2 }]}
                />
              }
            >
              {draft.editorMode === 'rich' && (
                <div className="mb-4">
                  <span id="tpl-theme-label" className="mb-2 block text-sm font-medium">Letterhead theme</span>
                  <ThemeCards value={draft.theme} onChange={theme => patch({ theme })} labelledBy="tpl-theme-label" />
                </div>
              )}
              {draft.editorMode === 'rich' ? (
                <RichHost
                  key={`rich-${editorKey}`}
                  initialDoc={draft.doc}
                  initialHtml={seedHtml ?? (draft.doc ? undefined : draft.html || undefined)}
                  theme={draft.theme}
                  placeholders={placeholders}
                  onChange={(doc, html) => setDraft(d => (html === d.html ? { ...d, doc } : { ...d, doc, html }))}
                />
              ) : (
                <HtmlCodeEditor key={`html-${editorKey}`} value={draft.html} placeholders={placeholders} minHeight={420}
                  onChange={html => patch({ html })} />
              )}
              <div className="mt-4 flex items-center gap-3 border-t pt-4">
                <Switch id="tpl-signature" checked={draft.includeSignature} onCheckedChange={v => patch({ includeSignature: v })} />
                <Label htmlFor="tpl-signature" className="font-normal">Include the sending account's signature</Label>
              </div>
            </Section>

            <Section title="Plain-text version" description="Optional. Generated automatically from the message when left off.">
              <div className="flex items-center gap-3">
                <Switch id="tpl-text" checked={draft.textEnabled} onCheckedChange={v => patch({ textEnabled: v })} />
                <Label htmlFor="tpl-text" className="font-normal">Write my own plain-text version</Label>
              </div>
              {draft.textEnabled && (
                <Textarea aria-label="Plain-text message" rows={8} value={draft.text} className="mt-3 font-mono text-[13px]"
                  placeholder={'Dear {Name},\n\n…'} onChange={e => patch({ text: e.target.value })} />
              )}
            </Section>
          </div>

          <aside className="min-w-0 space-y-3 lg:sticky lg:top-4 lg:self-start" aria-label="Preview">
            {senders.length > 1 && (
              <div className="flex items-center gap-2">
                <Label htmlFor="tpl-preview-sender" className="shrink-0 text-xs text-muted-foreground">Preview as</Label>
                <Select value={previewSender?.id ?? ''} onValueChange={setPreviewSenderId}>
                  <SelectTrigger id="tpl-preview-sender" size="sm" className="w-full bg-card"><SelectValue /></SelectTrigger>
                  <SelectContent>{senders.map(s => <SelectItem key={s.id} value={s.id}>{s.displayName}</SelectItem>)}</SelectContent>
                </Select>
              </div>
            )}
            <EmailPreview
              request={request}
              layout="rail"
              fromName={previewSender?.displayName}
              fromEmail={previewSender?.email}
              toLabel={SAMPLE_ROW.Email}
              emptyMessage={sendersQ.isLoading ? 'Loading…' : 'Add a sender account to preview this template with its letterhead and signature.'}
            />
            <p className="text-xs text-muted-foreground">Preview fills fields with sample values ({SAMPLE_ROW.Name}).</p>
          </aside>
        </div>
      </PageBody>

      <AlertDialog open={pendingMode !== null} onOpenChange={o => { if (!o) setPendingMode(null); }}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Switch to {pendingMode === 'html' ? 'HTML' : 'rich text'}?</AlertDialogTitle>
            <AlertDialogDescription>
              {pendingMode === 'html'
                ? 'The message will be converted to HTML source. The letterhead theme no longer applies in HTML mode, and switching back later may lose layout.'
                : 'The HTML will be imported into the rich-text editor. Complex layouts can be simplified or lost.'}
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Stay in {draft.editorMode === 'html' ? 'HTML' : 'rich text'}</AlertDialogCancel>
            <AlertDialogAction onClick={() => { if (pendingMode) applyMode(pendingMode); setPendingMode(null); }}>
              <RefreshCw /> Convert and switch
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>

      <AlertDialog open={confirmLeave !== null} onOpenChange={o => { if (!o) setConfirmLeave(null); }}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Leave without saving?</AlertDialogTitle>
            <AlertDialogDescription>Your changes to this template have not been saved and will be lost.</AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Keep editing</AlertDialogCancel>
            <AlertDialogAction variant="destructive" onClick={() => { const to = confirmLeave; setConfirmLeave(null); setSaved(draft); if (to) setTimeout(() => navigate(to), 0); }}>
              Discard changes
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </form>
  );
}

/** Mounted per editorKey: gives the editor its initial content once, then only listens. */
function RichHost({ initialDoc, initialHtml, theme, placeholders, onChange }: {
  initialDoc: unknown | null; initialHtml?: string; theme: ThemeId; placeholders: string[];
  onChange: (doc: unknown, html: string) => void;
}) {
  const [initial] = useState(() => ({ doc: initialDoc, html: initialHtml }));
  return (
    <EmailEditor
      doc={initial.doc}
      initialHtml={initial.html}
      theme={theme}
      placeholders={placeholders}
      minHeight={360}
      onChange={v => onChange(v.doc, v.html)}
    />
  );
}
