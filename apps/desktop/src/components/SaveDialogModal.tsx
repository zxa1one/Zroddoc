import React, { useEffect, useRef, useState } from 'react';
import { FolderOpen, Save, ShieldCheck, X } from 'lucide-react';
import type { SaveDefaultsPayload } from '../../electron/preload.js';

interface SaveDialogModalProps {
  defaults: SaveDefaultsPayload;
  onChooseDir: (currentDir: string) => Promise<string | null>;
  onConfirm: (dirPath: string, baseName: string) => Promise<boolean>;
  onClose: () => void;
}

export const SaveDialogModal: React.FC<SaveDialogModalProps> = ({
  defaults,
  onChooseDir,
  onConfirm,
  onClose,
}) => {
  const [baseName, setBaseName] = useState(defaults.suggestedBaseName);
  const [dirPath, setDirPath] = useState(defaults.defaultDir);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const input = nameInputRef.current;
    if (input) {
      input.focus();
      input.select();
    }
  }, []);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !saving) {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose, saving]);

  const cleanBase = baseName.trim().replace(/(?:\.doc[xm])+$/i, '').trim();
  const rawDirTrimmed = dirPath.trim();
  const cleanDir = rawDirTrimmed === '/' ? '/' : rawDirTrimmed.replace(/\/+$/, '');
  const previewPath =
    cleanDir && cleanBase
      ? `${cleanDir === '/' ? '' : cleanDir}/${cleanBase}.${defaults.extension}`
      : '请填写保存路径和文件名称';

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (saving) return;
    if (!cleanBase) {
      setError('请输入文件名称');
      nameInputRef.current?.focus();
      return;
    }
    if (!cleanDir) {
      setError('请选择或输入保存路径');
      return;
    }
    setError(null);
    setSaving(true);
    try {
      const done = await onConfirm(dirPath, baseName);
      if (done) onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setSaving(false);
    }
  };

  return (
    <div
      className="modal-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label="自定义保存路径与命名"
      onClick={() => {
        if (!saving) onClose();
      }}
    >
      <form
        className="save-dialog-card"
        onClick={(e) => e.stopPropagation()}
        onSubmit={(e) => void handleSubmit(e)}
      >
        <div className="save-dialog-header">
          <div>
            <h3>保存 Word 文档</h3>
            <p>自定义保存位置与文件名称，原样式与微软组件 100% 无损保留</p>
          </div>
          <button
            type="button"
            className="icon-btn"
            disabled={saving}
            onClick={onClose}
            title="关闭 (Esc)"
          >
            <X size={15} />
          </button>
        </div>

        <div className="save-dialog-body">
          <label className="save-field">
            <span className="save-field-label">文件名称</span>
            <div className="save-name-row">
              <input
                ref={nameInputRef}
                type="text"
                className="save-text-input"
                value={baseName}
                onChange={(e) => {
                  setBaseName(e.target.value);
                  if (error) setError(null);
                }}
                placeholder="例如：2026年项目总结"
                disabled={saving}
              />
              <span className="save-ext-badge" title={defaults.extension === 'docm' ? '启用宏文档自动保留 .docm 后缀' : '标准 Word 文档后缀'}>
                .{defaults.extension}
              </span>
            </div>
          </label>

          <label className="save-field">
            <span className="save-field-label">保存路径（文件夹）</span>
            <div className="save-dir-row">
              <input
                type="text"
                className="save-text-input"
                value={dirPath}
                onChange={(e) => {
                  setDirPath(e.target.value);
                  if (error) setError(null);
                }}
                placeholder="例如：/Users/你的用户名/Desktop"
                disabled={saving}
              />
              <button
                type="button"
                className="icon-btn save-browse-btn"
                disabled={saving}
                onClick={() => {
                  void onChooseDir(dirPath).then((picked) => {
                    if (picked) {
                      setDirPath(picked);
                      setError(null);
                    }
                  });
                }}
              >
                <FolderOpen size={14} />
                <span>选择路径…</span>
              </button>
            </div>
            {defaults.quickDirs.length > 0 && (
              <div className="save-quick-dirs">
                {defaults.quickDirs.map((d) => {
                  const active = dirPath.trim().replace(/\/+$/, '') === d.path.replace(/\/+$/, '');
                  return (
                    <button
                      key={d.path}
                      type="button"
                      className={`save-quick-chip ${active ? 'active' : ''}`}
                      disabled={saving}
                      onClick={() => {
                        setDirPath(d.path);
                        setError(null);
                      }}
                      title={d.path}
                    >
                      {d.label}
                    </button>
                  );
                })}
              </div>
            )}
          </label>

          <div className="save-preview-box">
            <ShieldCheck size={14} />
            <span className="save-preview-text" title={previewPath}>
              将保存至：{previewPath}
            </span>
          </div>

          {error && <div className="save-dialog-error">{error}</div>}
        </div>

        <div className="save-dialog-footer">
          <span className="save-shortcut-tip">提示：已有文件按 ⌘S 可快速原位覆盖保存</span>
          <div className="save-dialog-actions">
            <button type="button" className="icon-btn" disabled={saving} onClick={onClose}>
              取消
            </button>
            <button type="submit" className="icon-btn primary" disabled={saving}>
              <Save size={14} />
              <span>{saving ? '保存中…' : '确认保存'}</span>
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
