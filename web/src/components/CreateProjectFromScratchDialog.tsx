import { useMemo, useRef, useState } from 'react';
import { convertPdfFileToDocx } from '../lib/pdfToDocx';
import type { NewProjectValues } from './AddProjectDialog';
import {
    categoryHasNoArticleTitle,
    categoryLetter,
    findAuthorEmail,
    nextSlug,
    ORIGINAL_MATERIALS_SUBFOLDER,
    PROJECT_SUBFOLDERS,
    todayLocalIsoDate,
    toSharePointMonthParentPath,
    toSharePointProjectFolderName,
    toSheetFileName,
    type SlugSourceRow,
} from '../lib/newProjectForm';

export type CreateProjectFromScratchInput = {
    values: NewProjectValues;
    parentPath: string;
    folderName: string;
    files: File[];
};

type CreateProjectFromScratchDialogProps = {
    categories: string[];
    titles: string[];
    projects: SlugSourceRow[];
    saving: boolean;
    progressText?: string;
    msToken?: string;
    onClose: () => void;
    onCreate: (input: CreateProjectFromScratchInput) => void;
};

const WORD_FILE = /\.(doc|docx)$/i;
const PDF_FILE = /\.pdf$/i;

function formatFileSize(bytes: number): string {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function CreateProjectFromScratchDialog({
    categories,
    titles,
    projects,
    saving,
    progressText,
    msToken,
    onClose,
    onCreate,
}: CreateProjectFromScratchDialogProps) {
    const fileInputRef = useRef<HTMLInputElement | null>(null);
    const [files, setFiles] = useState<File[]>([]);
    const [dragOver, setDragOver] = useState(false);
    const [pdfPrompt, setPdfPrompt] = useState<File[]>([]);
    const [converting, setConverting] = useState(false);
    const [fileNotice, setFileNotice] = useState('');
    const [form, setForm] = useState(() => ({
        date: todayLocalIsoDate(),
        category: '',
        title: '',
        author: '',
        titleOfAddress: '',
        email: '',
        slug: '',
        comment: '',
    }));
    const [emailNote, setEmailNote] = useState('');
    const [slugNote, setSlugNote] = useState('');

    const categoryOptions = useMemo(() => {
        if (form.category && !categories.some((item) => item.toLowerCase() === form.category.toLowerCase())) {
            return [...categories, form.category];
        }
        return categories;
    }, [categories, form.category]);

    const sheetFileName = toSheetFileName(form.date, form.category, form.author, form.title);
    const parentPath = toSharePointMonthParentPath(form.date);
    const folderName = toSharePointProjectFolderName(form.date, form.category, form.author, form.title);
    const fullSharePointPath = parentPath && folderName ? `${parentPath}/${folderName}` : '';

    const appendFiles = (incoming: File[]) => {
        setFiles((prev) => {
            const seen = new Set(prev.map((file) => file.name.toLowerCase()));
            const next = [...prev];
            for (const file of incoming) {
                const key = file.name.toLowerCase();
                if (seen.has(key)) continue;
                seen.add(key);
                next.push(file);
            }
            return next;
        });
    };

    const addPickedFiles = (picked: FileList | File[]) => {
        const incoming = Array.from(picked);
        if (incoming.length === 0) return;
        const word: File[] = [];
        const pdfs: File[] = [];
        const rejected: string[] = [];
        for (const file of incoming) {
            if (WORD_FILE.test(file.name)) word.push(file);
            else if (PDF_FILE.test(file.name)) pdfs.push(file);
            else rejected.push(file.name);
        }
        if (word.length) appendFiles(word);
        const already = new Set(files.map((file) => file.name.toLowerCase()));
        const newPdfs = pdfs.filter((file) => !already.has(file.name.toLowerCase()));
        if (newPdfs.length) {
            appendFiles(newPdfs);
            setPdfPrompt((prev) => {
                const seen = new Set(prev.map((file) => file.name.toLowerCase()));
                const next = [...prev];
                for (const file of newPdfs) {
                    const key = file.name.toLowerCase();
                    if (seen.has(key)) continue;
                    seen.add(key);
                    next.push(file);
                }
                return next;
            });
        }
        setFileNotice(rejected.length ? `只接受 Word 和 PDF，已跳过：${rejected.join('、')}` : '');
    };

    const convertPromptedPdfs = async () => {
        if (pdfPrompt.length === 0 || converting) return;
        setConverting(true);
        setFileNotice('');
        const converted: File[] = [];
        const errors: string[] = [];
        for (const file of pdfPrompt) {
            try {
                converted.push(await convertPdfFileToDocx(file));
            } catch (error) {
                errors.push(error instanceof Error ? error.message : `无法转换 ${file.name}`);
            }
        }
        if (converted.length) appendFiles(converted);
        setConverting(false);
        setPdfPrompt([]);
        if (errors.length) setFileNotice(errors.join(' '));
    };

    const removeFileAt = (index: number) => {
        setFiles((prev) => prev.filter((_, i) => i !== index));
    };

    const onDateChange = (date: string) => {
        setForm((prev) => ({
            ...prev,
            date,
            slug: date && prev.category ? nextSlug(date, prev.category, projects) : prev.slug,
        }));
        setSlugNote('');
    };

    const onCategoryChange = (category: string) => {
        setForm((prev) => ({
            ...prev,
            category,
            slug: prev.date && category ? nextSlug(prev.date, category, projects) : '',
        }));
        setSlugNote('');
    };

    const canUpdateSlug = Boolean(form.date && categoryLetter(form.category));

    const updateSlugFromCategory = () => {
        const slug = nextSlug(form.date, form.category, projects);
        if (!slug) {
            setSlugNote('Need 文章类别 and 日期 to fill the slug.');
            return;
        }
        setForm((prev) => ({ ...prev, slug }));
        setSlugNote(slug === form.slug ? `Slug is already ${slug}.` : `Slug set to ${slug}.`);
    };

    const searchEmail = () => {
        const author = form.author.trim();
        if (!author) {
            setEmailNote('Fill in 作者 first.');
            return;
        }
        const email = findAuthorEmail(author, projects);
        if (!email) {
            setEmailNote(`No earlier email for ${author}.`);
            return;
        }
        setForm((prev) => ({ ...prev, email }));
        setEmailNote('');
    };

    const duplicateProject = Boolean(
        sheetFileName && projects.some((row) => (row.文件 || '').trim() === sheetFileName),
    );

    const canCreate = Boolean(
        msToken
        && sheetFileName
        && parentPath
        && folderName
        && form.slug.trim()
        && !duplicateProject
        && !saving
        && !converting,
    );

    const submit = () => {
        if (!canCreate) return;
        onCreate({
            values: {
                文件: sheetFileName,
                mainFolder: '',
                作者: form.author.trim(),
                称呼: form.titleOfAddress.trim(),
                作者电邮: form.email.trim(),
                文章类别: form.category.trim(),
                文章名: form.title.trim(),
                文章链接: '',
                slug: form.slug.trim(),
                comment: form.comment.trim(),
            },
            parentPath,
            folderName,
            files,
        });
    };

    return (
        <div className="scratch-backdrop" onClick={() => { if (!saving && !converting) onClose(); }}>
            <div className="scratch-dialog" onClick={(event) => event.stopPropagation()}>
                <div className="scratch-header">
                    <div>
                        <h2>Add a New Project</h2>
                        <p>Upload original file(s), create the SharePoint folder &amp; 6 subfolders, and add the row to Excel.</p>
                    </div>
                    <button type="button" className="scratch-close" onClick={onClose} disabled={saving || converting} aria-label="Close">×</button>
                </div>

                <div className="scratch-body">
                    {!msToken && (
                        <div className="scratch-note">Sign in with Microsoft first to create SharePoint folders and upload files.</div>
                    )}

                    <section>
                        <h3>上传文件 ({ORIGINAL_MATERIALS_SUBFOLDER})</h3>
                        <div
                            className={`scratch-dropzone scratch-span${dragOver ? ' scratch-dropzone-over' : ''}`}
                            onDragOver={(event) => {
                                event.preventDefault();
                                if (!saving && !converting) setDragOver(true);
                            }}
                            onDragLeave={() => setDragOver(false)}
                            onDrop={(event) => {
                                event.preventDefault();
                                setDragOver(false);
                                if (!saving && !converting && event.dataTransfer.files?.length) {
                                    addPickedFiles(event.dataTransfer.files);
                                }
                            }}
                        >
                            <input
                                ref={fileInputRef}
                                type="file"
                                multiple
                                accept=".doc,.docx,.pdf,application/msword,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/pdf"
                                disabled={saving || converting}
                                style={{ display: 'none' }}
                                onChange={(event) => {
                                    if (event.target.files?.length) {
                                        addPickedFiles(event.target.files);
                                    }
                                    event.target.value = '';
                                }}
                            />
                            <div className="scratch-drop-row">
                                <button
                                    type="button"
                                    className="scratch-pick-btn"
                                    disabled={saving || converting}
                                    onClick={() => fileInputRef.current?.click()}
                                >
                                    Choose File(s)
                                </button>
                                <span className="scratch-drop-hint">
                                    Word 和 PDF 都会上传。PDF 是原始记录，可以选择再转一份 Word。上传到 <strong>{ORIGINAL_MATERIALS_SUBFOLDER}</strong>
                                </span>
                            </div>
                            {fileNotice && <div className="scratch-note scratch-file-notice">{fileNotice}</div>}
                            {files.length > 0 && (
                                <ul className="scratch-file-list">
                                    {files.map((file, index) => (
                                        <li key={`${file.name}-${file.size}-${index}`}>
                                            <span className="scratch-file-name">{file.name}</span>
                                            <span className="scratch-file-meta">{formatFileSize(file.size)}</span>
                                            <button
                                                type="button"
                                                className="scratch-file-remove"
                                                disabled={saving}
                                                onClick={() => removeFileAt(index)}
                                            >
                                                Remove
                                            </button>
                                        </li>
                                    ))}
                                </ul>
                            )}
                        </div>
                    </section>

                    <section>
                        <h3>文章</h3>
                        <label className="scratch-field">
                            日期
                            <input
                                type="date"
                                value={form.date}
                                disabled={saving}
                                onChange={(event) => onDateChange(event.target.value)}
                            />
                        </label>
                        <label className="scratch-field">
                            文章类别
                            <select
                                value={form.category}
                                disabled={saving}
                                onChange={(event) => onCategoryChange(event.target.value)}
                            >
                                <option value="">Select a category</option>
                                {categoryOptions.map((option) => (
                                    <option key={option} value={option}>{option}</option>
                                ))}
                            </select>
                        </label>
                        <label className="scratch-field scratch-span">
                            文章名
                            <input
                                value={form.title}
                                disabled={saving}
                                placeholder={categoryHasNoArticleTitle(form.category) ? 'Not needed for this category' : 'Article title'}
                                onChange={(event) => setForm((prev) => ({ ...prev, title: event.target.value }))}
                            />
                        </label>
                        {categoryHasNoArticleTitle(form.category) && (
                            <div className="scratch-note scratch-span">This old category had no 文章名, so the title can stay empty.</div>
                        )}
                        <label className="scratch-field scratch-span">
                            slug
                            <div className="scratch-inline">
                                <input
                                    value={form.slug}
                                    disabled={saving}
                                    onChange={(event) => {
                                        setForm((prev) => ({ ...prev, slug: event.target.value }));
                                        setSlugNote('');
                                    }}
                                />
                                <button
                                    type="button"
                                    title="Fill YYYY-MM-letterNN from 文章类别 and 日期."
                                    disabled={!canUpdateSlug || saving}
                                    onClick={updateSlugFromCategory}
                                >
                                    Update slug
                                </button>
                            </div>
                        </label>
                        {slugNote && <div className="scratch-note scratch-span">{slugNote}</div>}
                        {form.category && !categoryLetter(form.category) && (
                            <div className="scratch-note scratch-span">This category has no slug letter. Type the slug yourself.</div>
                        )}
                    </section>

                    <section>
                        <h3>作者</h3>
                        <label className="scratch-field">
                            作者
                            <input
                                value={form.author}
                                disabled={saving}
                                onChange={(event) => setForm((prev) => ({ ...prev, author: event.target.value }))}
                            />
                        </label>
                        <label className="scratch-field">
                            称呼
                            <input
                                list="scratch-author-title-options"
                                value={form.titleOfAddress}
                                disabled={saving}
                                onChange={(event) => setForm((prev) => ({ ...prev, titleOfAddress: event.target.value }))}
                            />
                            <datalist id="scratch-author-title-options">
                                {titles.map((option) => <option key={option} value={option} />)}
                            </datalist>
                        </label>
                        <div className="scratch-field scratch-span">
                            <span>作者电邮</span>
                            <div className="scratch-inline">
                                <input
                                    value={form.email}
                                    disabled={saving}
                                    onChange={(event) => {
                                        setForm((prev) => ({ ...prev, email: event.target.value }));
                                        setEmailNote('');
                                    }}
                                />
                                <button type="button" disabled={saving} onClick={searchEmail}>Search</button>
                            </div>
                            {emailNote && <div className="scratch-note">{emailNote}</div>}
                        </div>
                    </section>

                    <section>
                        <h3>备注</h3>
                        <label className="scratch-field scratch-span">
                            备注
                            <textarea
                                value={form.comment}
                                disabled={saving}
                                rows={3}
                                placeholder="Notes for this 文件. Saved on the Excel 备注 column."
                                onChange={(event) => setForm((prev) => ({ ...prev, comment: event.target.value }))}
                            />
                        </label>
                    </section>

                    <section>
                        <h3>Preview</h3>
                        <div className="scratch-preview scratch-span">
                            <div className="scratch-preview-row">
                                <span>Excel 文件</span>
                                <strong>{sheetFileName || '—'}</strong>
                            </div>
                            <div className="scratch-preview-row">
                                <span>SharePoint Folder</span>
                                <strong>{fullSharePointPath || '—'}</strong>
                            </div>
                            <div className="scratch-preview-row">
                                <span>Subfolders ({PROJECT_SUBFOLDERS.length})</span>
                                <div className="scratch-subfolders">
                                    {PROJECT_SUBFOLDERS.map((sub) => (
                                        <span key={sub} className="scratch-subfolder-chip">{sub}</span>
                                    ))}
                                </div>
                            </div>
                        </div>
                        {duplicateProject && (
                            <div className="scratch-error scratch-span">A project row already exists for 文件: {sheetFileName}</div>
                        )}
                    </section>

                    {saving && progressText && (
                        <div className="scratch-progress">{progressText}</div>
                    )}
                </div>

                {pdfPrompt.length > 0 && (
                    <div className="scratch-confirm-backdrop" onClick={(event) => event.stopPropagation()}>
                        <div className="scratch-confirm" role="dialog" aria-labelledby="pdf-convert-title">
                            <h3 id="pdf-convert-title">PDF 会保留，要再转一份 Word 吗？</h3>
                            <p>
                                下面的 PDF 会作为原始记录上传。是否再根据文字生成一份 Word？
                                转出来的是可编辑文字，原来的图片和排版不会保留。
                            </p>
                            <ul>
                                {pdfPrompt.map((file) => <li key={file.name}>{file.name}</li>)}
                            </ul>
                            {converting && <div className="scratch-progress">正在转换成 Word…</div>}
                            <div className="scratch-confirm-actions">
                                <button type="button" className="scratch-cancel" disabled={converting} onClick={() => setPdfPrompt([])}>只留 PDF</button>
                                <button type="button" className="btn btn-create" disabled={converting} onClick={() => { void convertPromptedPdfs(); }}>同时转成 Word</button>
                            </div>
                        </div>
                    </div>
                )}

                <div className="scratch-actions">
                    <button type="button" className="scratch-cancel" onClick={onClose} disabled={saving || converting}>Cancel</button>
                    <button type="button" className="btn btn-create" onClick={submit} disabled={!canCreate}>
                        {saving ? (progressText || 'Creating…') : 'Create Project'}
                    </button>
                </div>
            </div>
            <style>{`
                .scratch-backdrop {
                    position: fixed;
                    inset: 0;
                    background: rgba(33, 37, 41, 0.45);
                    display: flex;
                    align-items: center;
                    justify-content: center;
                    z-index: 2100;
                    padding: 1.25rem;
                }
                .scratch-dialog {
                    position: relative;
                    display: flex;
                    flex-direction: column;
                    width: min(780px, 100%);
                    max-height: 90vh;
                    overflow: hidden;
                    background: #fff;
                    color: #212529;
                    border-radius: 12px;
                    box-shadow: 0 12px 40px rgba(15, 40, 70, 0.35);
                    text-align: left;
                }
                .scratch-header {
                    position: relative;
                    background: linear-gradient(135deg, #1f4b7a, #2f6aa8);
                    color: #fff;
                    padding: 1.1rem 3rem;
                    text-align: center;
                }
                .scratch-header h2 {
                    margin: 0;
                    font-size: 1.35rem;
                    letter-spacing: 0.02em;
                    line-height: 1.3;
                }
                .scratch-header p {
                    margin: 6px 0 0;
                    font-size: 0.92rem;
                    opacity: 0.92;
                }
                .scratch-close {
                    position: absolute;
                    top: 0.7rem;
                    right: 0.9rem;
                    border: none;
                    background: transparent;
                    color: rgba(255, 255, 255, 0.85);
                    font-size: 1.6rem;
                    line-height: 1;
                    padding: 0 0.15rem;
                    cursor: pointer;
                }
                .scratch-close:hover { color: #fff; }
                .scratch-body {
                    flex: 1;
                    overflow-y: auto;
                    background: #f4f7fb;
                    padding: 1rem 1.25rem;
                    display: flex;
                    flex-direction: column;
                    gap: 10px;
                }
                .scratch-dialog section {
                    display: grid;
                    grid-template-columns: 1fr 1fr;
                    gap: 0.75rem 1rem;
                    margin: 0;
                    padding: 0.85rem 1rem 1rem;
                    background: #fff;
                    border: 1px solid #dde5ee;
                    border-left: 4px solid #2f6aa8;
                    border-radius: 8px;
                    box-shadow: 0 2px 8px rgba(31, 75, 122, 0.08);
                }
                .scratch-dialog h3 {
                    grid-column: 1 / -1;
                    justify-self: start;
                    margin: 0;
                    padding: 2px 12px;
                    border-radius: 999px;
                    background: #1f4b7a;
                    color: #fff;
                    font-size: 0.85rem;
                    letter-spacing: 0.04em;
                }
                .scratch-field {
                    display: flex;
                    flex-direction: column;
                    gap: 0.3rem;
                    font-size: 0.86rem;
                    font-weight: 600;
                    color: #1f4b7a;
                }
                .scratch-span { grid-column: 1 / -1; }
                .scratch-dialog input,
                .scratch-dialog select,
                .scratch-dialog textarea {
                    width: 100%;
                    box-sizing: border-box;
                    padding: 0.55rem 0.65rem;
                    border: 1px solid #c5d0dc;
                    border-radius: 6px;
                    font-size: 0.95rem;
                    font-weight: 400;
                    background: #fff;
                    color: #212529;
                    color-scheme: light;
                }
                .scratch-dialog textarea {
                    min-height: 76px;
                    resize: vertical;
                    line-height: 1.45;
                }
                .scratch-dialog input:focus,
                .scratch-dialog select:focus,
                .scratch-dialog textarea:focus {
                    outline: none;
                    border-color: #2f6aa8;
                    box-shadow: 0 0 0 2px rgba(47, 106, 168, 0.2);
                }
                .scratch-inline {
                    display: flex;
                    gap: 0.5rem;
                }
                .scratch-inline button,
                .scratch-pick-btn {
                    padding: 0.55rem 0.9rem;
                    border-radius: 6px;
                    border: 1px solid #2f6aa8;
                    background: #e3edf8;
                    color: #1f4b7a;
                    font-weight: 600;
                    cursor: pointer;
                    white-space: nowrap;
                }
                .scratch-inline button:hover,
                .scratch-pick-btn:hover { background: #d3e3f5; }
                .scratch-inline button:disabled,
                .scratch-pick-btn:disabled { opacity: 0.55; cursor: not-allowed; }
                .scratch-dropzone {
                    border: 1.5px dashed #9fb8d4;
                    border-radius: 8px;
                    background: #f7fafd;
                    padding: 0.75rem 0.85rem;
                    transition: background 0.15s ease, border-color 0.15s ease;
                }
                .scratch-dropzone-over {
                    background: #e8f1fb;
                    border-color: #2f6aa8;
                }
                .scratch-drop-row {
                    display: flex;
                    align-items: center;
                    flex-wrap: wrap;
                    gap: 0.65rem;
                }
                .scratch-drop-hint {
                    font-size: 0.85rem;
                    color: #4b5d70;
                }
                .scratch-file-notice { margin-top: 0.7rem; }
                .scratch-confirm-backdrop {
                    position: absolute;
                    inset: 0;
                    background: rgba(33, 37, 41, 0.45);
                    display: flex;
                    align-items: center;
                    justify-content: center;
                    z-index: 3;
                    padding: 1.25rem;
                }
                .scratch-confirm {
                    width: min(460px, 100%);
                    background: #fff;
                    color: #212529;
                    border-radius: 10px;
                    padding: 1.1rem 1.2rem 1rem;
                    box-shadow: 0 12px 40px rgba(15, 40, 70, 0.35);
                }
                .scratch-confirm h3 {
                    margin: 0 0 0.55rem;
                    padding: 0;
                    background: none;
                    color: #1f4b7a;
                    border-radius: 0;
                    font-size: 1.05rem;
                    letter-spacing: 0;
                }
                .scratch-confirm p {
                    margin: 0 0 0.7rem;
                    font-size: 0.9rem;
                    line-height: 1.45;
                }
                .scratch-confirm ul {
                    margin: 0 0 0.85rem;
                    padding-left: 1.2rem;
                    font-size: 0.88rem;
                    color: #1f4b7a;
                }
                .scratch-confirm-actions {
                    display: flex;
                    justify-content: flex-end;
                    gap: 10px;
                }
                .scratch-confirm-actions .btn:disabled,
                .scratch-confirm-actions .scratch-cancel:disabled { opacity: 0.55; cursor: not-allowed; }
                .scratch-file-list {
                    list-style: none;
                    margin: 0.7rem 0 0;
                    padding: 0;
                    border: 1px solid #dde5ee;
                    border-radius: 6px;
                    background: #fff;
                }
                .scratch-file-list li {
                    display: flex;
                    align-items: center;
                    gap: 0.6rem;
                    padding: 0.45rem 0.7rem;
                    border-bottom: 1px solid #eef1f5;
                    font-size: 0.88rem;
                }
                .scratch-file-list li:last-child { border-bottom: none; }
                .scratch-file-name {
                    flex: 1;
                    min-width: 0;
                    overflow: hidden;
                    text-overflow: ellipsis;
                    white-space: nowrap;
                    font-weight: 500;
                    color: #1f4b7a;
                }
                .scratch-file-meta {
                    font-size: 0.8rem;
                    color: #6c757d;
                    white-space: nowrap;
                }
                .scratch-file-remove {
                    border: 1px solid #d5dbe2;
                    background: #fff;
                    color: #a61c1c;
                    border-radius: 4px;
                    padding: 0.2rem 0.55rem;
                    font-size: 0.8rem;
                    cursor: pointer;
                }
                .scratch-file-remove:hover { background: #fdecec; border-color: #e2a4a4; }
                .scratch-preview {
                    background: #eef4fb;
                    border: 1px solid #dde5ee;
                    border-radius: 8px;
                    padding: 0.75rem 0.85rem;
                    display: flex;
                    flex-direction: column;
                    gap: 0.55rem;
                }
                .scratch-preview-row span {
                    display: block;
                    color: #5b6b7c;
                    font-size: 0.78rem;
                    margin-bottom: 0.15rem;
                }
                .scratch-preview-row strong {
                    font-weight: 600;
                    color: #1f4b7a;
                    word-break: break-word;
                }
                .scratch-subfolders {
                    display: flex;
                    flex-wrap: wrap;
                    gap: 0.35rem;
                }
                .scratch-subfolder-chip {
                    display: inline-block;
                    padding: 0.15rem 0.55rem;
                    border-radius: 999px;
                    background: #fff;
                    border: 1px solid #cddae8;
                    color: #1f4b7a;
                    font-size: 0.78rem;
                    font-weight: 500;
                }
                .scratch-note {
                    color: #8a4b00;
                    background: #fff7e6;
                    border: 1px solid #f5c26b;
                    border-radius: 6px;
                    font-weight: 400;
                    padding: 0.4rem 0.6rem;
                    font-size: 0.82rem;
                }
                .scratch-error {
                    color: #9b1c1c;
                    background: #fdecec;
                    border: 1px solid #f2b4b4;
                    border-radius: 6px;
                    padding: 0.45rem 0.65rem;
                    font-size: 0.84rem;
                    font-weight: 500;
                }
                .scratch-progress {
                    color: #1f4b7a;
                    background: #e3edf8;
                    border: 1px solid #a8c7e8;
                    border-radius: 6px;
                    padding: 0.55rem 0.75rem;
                    font-size: 0.88rem;
                    font-weight: 600;
                }
                .scratch-actions {
                    display: flex;
                    justify-content: flex-end;
                    gap: 10px;
                    padding: 0.85rem 1.25rem;
                    border-top: 1px solid #dde5ee;
                    background: #fff;
                }
                .scratch-cancel {
                    padding: 8px 18px;
                    border-radius: 6px;
                    border: 1px solid #c5d0dc;
                    background: #fff;
                    color: #374151;
                    cursor: pointer;
                    font-size: 14px;
                }
                .scratch-cancel:hover { background: #f1f4f8; }
                .scratch-actions .btn:disabled { opacity: 0.55; cursor: not-allowed; }
                @media (max-width: 680px) {
                    .scratch-dialog section { grid-template-columns: 1fr; }
                    .scratch-span { grid-column: auto; }
                }
            `}</style>
        </div>
    );
}
