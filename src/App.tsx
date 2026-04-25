import { useMemo, useState } from 'react';
import { generateWordDocument, prepareForWord } from './wordify';
import styles from './App.module.css';

export default function App() {
  const [input, setInput] = useState('');
  const [copied, setCopied] = useState(false);
  const [downloading, setDownloading] = useState(false);

  const output = useMemo(() => prepareForWord(input), [input]);

  async function handleCopy() {
    try {
      await navigator.clipboard.writeText(output.plainText);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      setCopied(false);
    }
  }

  async function handleDownloadDocx() {
    if (!input.trim()) return;
    try {
      setDownloading(true);
      const generated = await generateWordDocument(input);
      const blob = new Blob([generated], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = 'word-export.docx';
      link.style.display = 'none';
      document.body.append(link);
      link.click();
      window.setTimeout(() => {
        URL.revokeObjectURL(url);
        link.remove();
      }, 3000);
    } finally {
      setDownloading(false);
    }
  }

  return (
    <div className={styles.page}>
      <header className={styles.header}>
        <h1 className={styles.title}>Markdown → текст для Word</h1>
        <p className={styles.subtitle}>
          Копирование даёт обычные символы и текст. Если нужны настоящие формулы Word, используй
          <code> Скачать .docx </code>. Формулы в формате <code> $...$ </code>, <code>$$...$$</code>,
          блока <code>```math```</code> и похожие формульные строки обрабатываются при экспорте.
        </p>
      </header>

      <div className={styles.grid}>
        <section className={styles.panel}>
          <div className={styles.labelRow}>
            <label className={styles.label} htmlFor="md-input">
              Исходный markdown
            </label>
            <span className={styles.count}>{input.length} симв.</span>
          </div>
          <textarea
            id="md-input"
            className={styles.textarea}
            value={input}
            onChange={(e) => setInput(e.target.value)}
            placeholder="Вставьте текст в формате markdown…"
            spellCheck={false}
          />
        </section>

        <section className={styles.panel}>
          <div className={styles.outHead}>
            <div className={styles.outTitle}>
              <span className={styles.label}>Предпросмотр для Word</span>
              <span className={styles.count}>{output.plainText.length} симв.</span>
            </div>
            <div className={styles.actions}>
              <button
                type="button"
                className={styles.copyBtn}
                onClick={handleCopy}
                disabled={!output.plainText}
              >
                {copied ? 'Скопировано' : 'Скопировать для Word'}
              </button>
              <button
                type="button"
                className={styles.copyBtn}
                onClick={handleDownloadDocx}
                disabled={!input.trim() || downloading}
              >
                {downloading ? 'Собираю .docx…' : 'Скачать .docx'}
              </button>
            </div>
          </div>
          <div
            className={`${styles.preview} ${styles.output}`}
            dangerouslySetInnerHTML={{ __html: output.html }}
          />
          <details className={styles.details}>
            <summary className={styles.summary}>Показать plain text</summary>
            <textarea
              className={`${styles.textarea} ${styles.output}`}
              value={output.plainText}
              readOnly
              spellCheck={false}
            />
          </details>
        </section>
      </div>
    </div>
  );
}
