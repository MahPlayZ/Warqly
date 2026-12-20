import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { DocxEditor, useFonts } from '@docx-editor.dev/react';
import { commandForSlot, acceptedTextRanges } from '@docx-editor.dev/core/editor';
import { checkParagraphs, available as spellAvailable, userDictionary, misspelled } from './spell.js';
import { packagedFonts } from '@docx-editor.dev/fonts';
import '@docx-editor.dev/core/styles/editor.css';
import { ar } from '@docx-editor.dev/i18n/ar';
import { en } from '@docx-editor.dev/i18n/en';
import { makeT, defaultLanguage } from './strings.js';
import { BLANK_DOCX_B64 } from './blankDocx.js';
import { host as api } from './host.js';
import { preflight } from './preflight.js';
import { writeShadow, readShadows, clearShadow } from './recovery.js';
import { convertDocx } from './exportText.js';
import { readOutline, withBlockIds } from './outline.js';
import { createBrowserAutomationHost } from '@docx-editor.dev/core/editor';
import { PageSetup } from './pageSetup.jsx';
import './app.css';

function bytesToB64(bytes) {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function b64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
  return out;
}

let tabSeq = 0;

/* One shadow per document: its path when it has one, its tab id until it does. */
function shadowKey(tab) {
  return tab.path ? `path:${tab.path}` : `tab:${tab.id}`;
}

function blankTab(name) {
  tabSeq += 1;
  return {
    id: `tab-${tabSeq}`,
    bytes: b64ToBytes(BLANK_DOCX_B64),
    path: null,
    name: name || 'Untitled.docx',
    dirty: false,
    blank: true,
  };
}

function countStats(editor) {
  const stats = { words: 0, chars: 0, pages: 0 };
  if (!editor) return stats;
  try {
    const paragraphs = editor.getParagraphs ? editor.getParagraphs() : [];
    for (const p of paragraphs) {
      const text = String(p.acceptedText ?? p.text ?? '').trim();
      if (!text) continue;
      stats.words += text.split(/\s+/).filter(Boolean).length;
      stats.chars += text.length;
    }
  } catch (err) {
    /* ignore */
  }
  const rendered = document.querySelectorAll('.qalam-tab-pane:not([hidden]) .docx-page').length;
  if (rendered) stats.pages = rendered;
  return stats;
}

/* Build a print-only copy of the pages so PDF export contains the document and nothing else. */
function preparePrint(editor) {
  cleanupPrint();
  const pages = Array.from(document.querySelectorAll('.qalam-tab-pane:not([hidden]) .docx-page'));
  if (!pages.length) return null;

  let zoom = 1;
  let pageW = 0;
  let pageH = 0;
  try {
    const snap = editor.snapshot ? editor.snapshot() : null;
    if (snap && typeof snap.zoom === 'number' && snap.zoom > 0) zoom = snap.zoom;
    const setup = editor.getPageSetup ? editor.getPageSetup() : null;
    if (setup && setup.pageWidthTwips && setup.pageHeightTwips) {
      pageW = setup.pageWidthTwips / 15;
      pageH = setup.pageHeightTwips / 15;
    }
  } catch (err) {
    /* fall back to the measured size */
  }
  if (!pageW || !pageH) {
    pageW = (parseFloat(pages[0].style.width) || pages[0].offsetWidth) / zoom;
    pageH = (parseFloat(pages[0].style.height) || pages[0].offsetHeight) / zoom;
  }

  const root = document.createElement('div');
  root.id = 'qalam-print-root';
  pages.forEach((page) => {
    const wrap = document.createElement('div');
    wrap.className = 'qalam-print-page';
    wrap.style.width = `${pageW}px`;
    wrap.style.height = `${pageH}px`;
    const clone = page.cloneNode(true);
    clone.style.position = 'relative';
    clone.style.left = '0';
    clone.style.top = '0';
    clone.style.margin = '0';
    clone.style.boxShadow = 'none';
    clone.style.transform = zoom === 1 ? 'none' : `scale(${1 / zoom})`;
    clone.style.transformOrigin = '0 0';
    wrap.appendChild(clone);
    root.appendChild(wrap);
  });
  document.body.appendChild(root);

  const style = document.createElement('style');
  style.id = 'qalam-print-page-size';
  style.textContent = `@page { size: ${pageW}px ${pageH}px; margin: 0; }`;
  document.head.appendChild(style);
  document.body.classList.add('qalam-printing');
  return { pageW, pageH };
}

function cleanupPrint() {
  document.body.classList.remove('qalam-printing');
  const root = document.getElementById('qalam-print-root');
  if (root) root.remove();
  const style = document.getElementById('qalam-print-page-size');
  if (style) style.remove();
}

function FindBar({ getEditor, tabs, activeId, onJump, onClose, t, dir }) {
  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [scope, setScope] = useState('doc');
  const [count, setCount] = useState(0);
  const [index, setIndex] = useState(-1);
  const [note, setNote] = useState('');
  const [groups, setGroups] = useState([]);
  const [allIndex, setAllIndex] = useState(-1);
  const matchesRef = useRef([]);
  const inputRef = useRef(null);

  useEffect(() => {
    if (inputRef.current) inputRef.current.focus();
  }, []);

  const search = useCallback(
    (text) => {
      const editor = getEditor();
      matchesRef.current = [];
      setCount(0);
      setIndex(-1);
      setNote('');
      if (!editor || !text) return;
      let found = [];
      try {
        found = editor.findMatches(text) || [];
      } catch (err) {
        found = [];
      }
      if (found.length && Array.isArray(found[0])) found = found[0];
      matchesRef.current = found;
      setCount(found.length);
      if (found.length) {
        setIndex(0);
        try {
          editor.selectMatch(found[0]);
        } catch (err) {
          /* ignore */
        }
      } else {
        setNote(t('find.none'));
      }
    },
    [getEditor, t]
  );

  /* One query, every open document. Read-only: it asks each open editor for its own matches
     and never touches the text, so a search can never dirty a document. */
  const searchAll = useCallback(
    (text) => {
      setGroups([]);
      setAllIndex(-1);
      setNote('');
      if (!text) return;
      const found = [];
      for (const tab of tabs) {
        const editor = getEditor(tab.id);
        if (!editor || typeof editor.findMatches !== 'function') continue;
        let hits = [];
        try {
          hits = editor.findMatches(text) || [];
        } catch (err) {
          hits = [];
        }
        if (hits.length && Array.isArray(hits[0])) hits = hits[0];
        if (hits.length) {
          found.push({
            tabId: tab.id,
            name: tab.name || t('status.newDoc'),
            matches: hits,
          });
        }
      }
      setGroups(found);
      if (!found.length) setNote(t('find.all.none'));
    },
    [getEditor, tabs, t]
  );

  useEffect(() => {
    if (scope !== 'all') return undefined;
    const timer = setTimeout(() => searchAll(query), 180);
    return () => clearTimeout(timer);
  }, [query, scope, searchAll]);

  const total = groups.reduce((n, group) => n + group.matches.length, 0);

  const flat = [];
  for (const group of groups) {
    for (const match of group.matches) flat.push({ tabId: group.tabId, match });
  }

  useEffect(() => {
    if (scope !== 'all') return undefined;
    document.body.dataset.findall = JSON.stringify({
      query,
      total,
      docs: groups.map((group) => ({ name: group.name, count: group.matches.length })),
    });
    return undefined;
  }, [scope, query, groups, total]);

  const step = (delta) => {
    const editor = getEditor();
    const found = matchesRef.current;
    if (!editor || !found.length) return;
    const next = (index + delta + found.length) % found.length;
    setIndex(next);
    try {
      editor.selectMatch(found[next]);
    } catch (err) {
      /* ignore */
    }
  };

  const stepAll = (delta) => {
    if (!flat.length) return;
    let next;
    if (allIndex < 0) next = delta > 0 ? 0 : flat.length - 1;
    else next = (allIndex + delta + flat.length) % flat.length;
    setAllIndex(next);
    onJump(flat[next].tabId, flat[next].match);
  };

  const jump = (at) => {
    if (!flat[at]) return;
    setAllIndex(at);
    onJump(flat[at].tabId, flat[at].match);
  };

  const replaceCurrent = async () => {
    const editor = getEditor();
    const found = matchesRef.current;
    if (!editor || !found.length) return;
    const at = index < 0 ? 0 : index;
    try {
      await editor.exec({ type: 'replaceMatch', match: found[at], text: replacement });
    } catch (err) {
      setNote(t('find.failed'));
    }
    search(query);
  };

  const replaceAll = async () => {
    const editor = getEditor();
    const found = matchesRef.current;
    if (!editor || !found.length) return;
    let done = 0;
    for (let i = found.length - 1; i >= 0; i -= 1) {
      try {
        await editor.exec({ type: 'replaceMatch', match: found[i], text: replacement });
        done += 1;
      } catch (err) {
        /* skip */
      }
    }
    setNote(t('find.replaced', { count: done }));
    search(query);
  };

  const switchScope = (next) => {
    setScope(next);
    setNote('');
    if (next === 'all') {
      matchesRef.current = [];
      setCount(0);
      setIndex(-1);
      searchAll(query);
    } else {
      setGroups([]);
      setAllIndex(-1);
      search(query);
    }
  };

  const summary =
    scope === 'all'
      ? total
        ? t('find.all.summary', { count: total, docs: groups.length })
        : note
      : count
        ? `${index + 1} / ${count}`
        : note;

  let cursor = 0;

  return (
    <div className="qalam-find-wrap" dir={dir}>
      <div className="qalam-find">
        {tabs.length > 1 && (
          <div className="qalam-find-scope">
            <button
              type="button"
              data-scope="doc"
              className={scope === 'doc' ? 'qalam-find-scope-on' : ''}
              aria-pressed={scope === 'doc'}
              onClick={() => switchScope('doc')}
            >
              {t('find.scope.doc')}
            </button>
            <button
              type="button"
              data-scope="all"
              className={scope === 'all' ? 'qalam-find-scope-on' : ''}
              aria-pressed={scope === 'all'}
              onClick={() => switchScope('all')}
            >
              {t('find.scope.all')}
            </button>
          </div>
        )}
        <input
          ref={inputRef}
          value={query}
          placeholder={scope === 'all' ? t('find.placeholder.all') : t('find.placeholder')}
          onChange={(e) => {
            const value = e.target.value;
            setQuery(value);
            if (scope === 'doc') search(value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              if (scope === 'all') stepAll(e.shiftKey ? -1 : 1);
              else step(e.shiftKey ? -1 : 1);
            }
            if (e.key === 'Escape') onClose();
          }}
        />
        <span className="qalam-find-count">{summary || ''}</span>
        <button
          type="button"
          onClick={() => (scope === 'all' ? stepAll(-1) : step(-1))}
          title={t('find.prev')}
        >
          ↑
        </button>
        <button
          type="button"
          onClick={() => (scope === 'all' ? stepAll(1) : step(1))}
          title={t('find.next')}
        >
          ↓
        </button>
        {scope === 'doc' ? (
          <>
            <input
              value={replacement}
              placeholder={t('find.replace')}
              onChange={(e) => setReplacement(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') replaceCurrent();
                if (e.key === 'Escape') onClose();
              }}
            />
            <button type="button" onClick={replaceCurrent}>
              {t('find.replaceOne')}
            </button>
            <button type="button" onClick={replaceAll}>
              {t('find.replaceAll')}
            </button>
          </>
        ) : (
          <span className="qalam-find-note">{t('find.all.replaceOff')}</span>
        )}
        <button type="button" className="qalam-find-close" onClick={onClose} title={t('find.close')}>
          ✕
        </button>
      </div>
      {scope === 'all' && groups.length > 0 && (
        <ul className="qalam-find-results">
          {groups.map((group) => (
            <li key={group.tabId} className="qalam-find-doc">
              <div className="qalam-find-docname">
                <span>{group.name}</span>
                <span className="qalam-find-doccount">{group.matches.length}</span>
              </div>
              <ul>
                {group.matches.map((match, i) => {
                  const at = cursor;
                  cursor += 1;
                  return (
                    <li key={`${match.blockId}:${match.start}:${i}`} className="qalam-find-hit">
                      <button
                        type="button"
                        className={at === allIndex ? 'qalam-find-hit-on' : ''}
                        onClick={() => jump(at)}
                      >
                        <span className="qalam-find-context">{match.contextBefore}</span>
                        <mark>{match.text}</mark>
                        <span className="qalam-find-context">{match.contextAfter}</span>
                      </button>
                    </li>
                  );
                })}
              </ul>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

export default function App() {
  const fonts = useFonts(packagedFonts());
  const [tabs, setTabs] = useState(() => [blankTab()]);
  const [activeId, setActiveId] = useState(() => tabs[0]?.id);
  const [stats, setStats] = useState({ words: 0, chars: 0, pages: 0 });
  const [status, setStatus] = useState('');
  const [findOpen, setFindOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [ask, setAsk] = useState(null);
  const [notice, setNoticeState] = useState(null);
  const [recovery, setRecovery] = useState(null);
  const [templatesOpen, setTemplatesOpen] = useState(false);
  const [spellOn, setSpellOn] = useState(false);
  const [spellReady, setSpellReady] = useState(false);
  const [setupOpen, setSetupOpen] = useState(false);
  const [setupState, setSetupState] = useState(null);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [outline, setOutline] = useState([]);
  const [lang, setLang] = useState(defaultLanguage);
  const t = useMemo(() => makeT(lang), [lang]);
  const dir = lang === 'ar' ? 'rtl' : 'ltr';
  /* Which build of this page the desktop shell unpacked, shown so a stale copy is visible. */
  const buildStamp = new URLSearchParams(location.search).get('build') || '';
  const [spellCount, setSpellCount] = useState(0);
  const [spellWords, setSpellWords] = useState([]);
  const [userWords, setUserWords] = useState({ ar: [], en: [] });
  const [userWordsPath, setUserWordsPath] = useState('');
  const ignoredRef = useRef(new Set());
  const spellCacheRef = useRef(new Map());

  /* The headings of the open document, read from the bytes as last saved or opened: a heading
     renamed and saved is a heading the pane has to show, and the editor's own paragraphs carry
     no style id to read a level from. `savedBytes` is a fresh array on every save, so the list
     rebuilds then; the tab's `bytes` stay the document as opened, which nothing may reload from. */
  const outlineTab = tabs.find((tab) => tab.id === activeId) || {};
  const outlineBytes = outlineTab.savedBytes || outlineTab.bytes || null;
  useEffect(() => {
    if (!outlineOpen) {
      setOutline([]);
      return undefined;
    }
    let cancelled = false;
    const build = () => {
      const editor = editorsRef.current.get(activeId);
      const headings = readOutline(outlineBytes);
      const paragraphs = editor && editor.getParagraphs ? editor.getParagraphs() : [];
      if (!cancelled) setOutline(withBlockIds(headings, paragraphs));
    };
    build();
    /* A document that is still laying out has no paragraphs yet; ask again once it has. */
    const timer = setTimeout(build, 900);
    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [outlineOpen, outlineBytes, activeId]);

  /* Scroll the editor to a heading through its own scroll container. */
  const goToHeading = useCallback(
    (heading) => {
      const editor = editorsRef.current.get(activeId);
      if (!editor || !heading.blockId || !editor.scrollToBlock) return;
      editor.scrollToBlock(heading.blockId, { block: 'start' });
    },
    [activeId]
  );

  const setNotice = useCallback((value) => {
    setNoticeState(value);
    if (value && value.text) document.body.dataset.lastNotice = value.text;
  }, []);

  const editorsRef = useRef(new Map());
  const baselineRef = useRef(new Map());
  const comparingRef = useRef(new Set());
  const armedRef = useRef(new Map());
  const revisionRef = useRef(0);
  const tabsRef = useRef(tabs);
  const activeIdRef = useRef(activeId);
  const statsTimer = useRef(0);

  tabsRef.current = tabs;
  activeIdRef.current = activeId;

  const activeTab = tabs.find((t) => t.id === activeId) || tabs[0];
  const getEditor = useCallback(
    (id) => editorsRef.current.get(id || activeIdRef.current) || null,
    []
  );

  /* A search hit in another document: switch to that document, then put the selection on the
     match once its pane is on screen. The editor exists the whole time - every open tab keeps
     one mounted - so the only thing that has to wait is the scroll. */
  const [pendingJump, setPendingJump] = useState(null);
  const jumpToMatch = useCallback((tabId, match) => {
    setActiveId(tabId);
    setPendingJump({ tabId, match });
  }, []);
  useEffect(() => {
    if (!pendingJump || pendingJump.tabId !== activeId) return undefined;
    const { tabId, match } = pendingJump;
    setPendingJump(null);
    const reveal = () => {
      const editor = editorsRef.current.get(tabId);
      if (!editor) return;
      try {
        editor.selectMatch(match);
      } catch (err) {
        /* ignore */
      }
      try {
        if (match.blockId && editor.scrollToBlock) editor.scrollToBlock(match.blockId, { block: 'center' });
      } catch (err) {
        /* ignore */
      }
    };
    /* A pane that was hidden until this commit has no layout yet, so the first scroll can land
       on a surface of zero height. Select straight away, then scroll again once it is drawn. */
    reveal();
    const timers = [setTimeout(reveal, 120), setTimeout(reveal, 320)];
    return () => timers.forEach((id) => clearTimeout(id));
  }, [pendingJump, activeId]);

  /* Zoom: page width by default, or a fixed scale. The choice is remembered between runs -
     a small laptop wants to be set once, not every morning. */
  const [zoomChoice, setZoomChoice] = useState(() => {
    try {
      const raw = localStorage.getItem('warqly.zoom');
      if (raw) {
        const saved = JSON.parse(raw);
        if (saved && saved.mode === 'fit') return { mode: 'fit' };
        if (saved && saved.mode === 'fixed' && typeof saved.level === 'number' && saved.level > 0) {
          return { mode: 'fixed', level: saved.level };
        }
      }
    } catch (err) {
      /* a stored value this build cannot read is ignored, not fatal */
    }
    return { mode: 'fit' };
  });
  const zoomRef = useRef(zoomChoice);
  zoomRef.current = zoomChoice;

  const applyZoom = useCallback((editor, choice) => {
    if (!editor) return;
    try {
      if (choice.mode === 'fit') editor.setZoomMode({ type: 'fit', fit: 'pageWidth' });
      else editor.setZoom(choice.level);
    } catch (err) {
      /* an editor that is not ready keeps its own scale */
    }
  }, []);

  const chooseZoom = useCallback(
    (choice) => {
      setZoomChoice(choice);
      try {
        localStorage.setItem('warqly.zoom', JSON.stringify(choice));
      } catch (err) {
        /* storage turned off: it still zooms, it just forgets */
      }
      editorsRef.current.forEach((editor) => applyZoom(editor, choice));
    },
    [applyZoom]
  );

  /* Page width has to follow the room the page actually has: a window that shrinks, or the
     navigation pane opening, changes that room while the program runs. The engine computes its
     fit once and does not recompute it from a container resize, so the scale is worked out here
     and handed to it as a fixed zoom. The authored page width is recovered from the scale the
     engine is using now, so this needs no page-size knowledge of its own. */
  const hostRef = useRef(null);
  const fitToWidth = useCallback((editor) => {
    if (!editor || !editor.getZoom || !editor.setZoom) return;
    const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
    const page = pane ? pane.querySelector('.docx-page') : null;
    const scroller = pane
      ? Array.from(pane.querySelectorAll('*')).find((el) => {
          if (el.clientWidth < 100) return false;
          const overflow = getComputedStyle(el).overflowX;
          return overflow === 'auto' || overflow === 'scroll';
        })
      : null;
    if (!page || !scroller) return;
    const scale = editor.getZoom();
    if (!scale) return;
    const authored = page.getBoundingClientRect().width / scale;
    if (!authored) return;
    /* The page sits inside the scroller with a fixed gutter on each side; 52px is what the
       engine leaves at every width measured (900, 1280, 1600). */
    const room = Math.max(120, scroller.clientWidth - 52);
    const wanted = Math.min(2, Math.max(0.25, room / authored));
    if (Math.abs(wanted - scale) > 0.005) {
      try {
        editor.setZoom(wanted);
      } catch (err) {
        /* an editor that is not ready keeps its own scale */
      }
    }
  }, []);

  useEffect(() => {
    let timer = null;
    const refit = () => {
      if (zoomRef.current.mode !== 'fit') return;
      if (timer) clearTimeout(timer);
      timer = setTimeout(() => {
        editorsRef.current.forEach((editor) => fitToWidth(editor));
      }, 140);
    };
    window.addEventListener('resize', refit);
    const host = hostRef.current;
    let observer = null;
    if (host && typeof ResizeObserver !== 'undefined') {
      observer = new ResizeObserver(refit);
      observer.observe(host);
    }
    return () => {
      window.removeEventListener('resize', refit);
      if (observer) observer.disconnect();
      if (timer) clearTimeout(timer);
    };
  }, [fitToWidth]);

  /* Opening or closing the navigation pane changes the room beside the page with no window
     resize to hear about, so the same fit is asked for again once the pane has been drawn. */
  useEffect(() => {
    if (zoomRef.current.mode !== 'fit') return undefined;
    const timer = setTimeout(() => {
      editorsRef.current.forEach((editor) => fitToWidth(editor));
    }, 220);
    return () => clearTimeout(timer);
  }, [outlineOpen, fitToWidth]);

  /* Test hook: one query across every open document, then jump to a hit in the other one. */
  useEffect(() => {
    if (!location.search.includes('autotest=findall')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const api = window.__qalamTest;
        const firstPaneTop = (() => {
          const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
          if (!pane) return null;
          const scroller = Array.from(pane.querySelectorAll('*')).find((el) => el.scrollHeight > el.clientHeight + 40);
          return scroller ? Math.round(scroller.scrollTop) : null;
        })();
        await api.addTabFromUrl('./fixtures/long-heading.docx', 'long-heading.docx');
        await new Promise((r) => setTimeout(r, 700));
        setFindOpen(true);
        await new Promise((r) => setTimeout(r, 300));
        const wrap = document.querySelector('.qalam-find-wrap');
        const allButton = wrap.querySelector('.qalam-find-scope button[data-scope="all"]');
        const input = wrap.querySelector('input');
        const setValue = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
        /* first the ordinary in-document find, which this bar did before today */
        setValue.call(input, 'heading');
        input.dispatchEvent(new Event('input', { bubbles: true }));
        await new Promise((r) => setTimeout(r, 400));
        const docScopeCount = (wrap.querySelector('.qalam-find-count') || {}).textContent || null;
        if (allButton) allButton.click();
        await new Promise((r) => setTimeout(r, 800));
        const summary = JSON.parse(document.body.dataset.findall || '{}');
        const dirtyAfterSearch = api.state().tabs.map((tab) => tab.dirty);
        const hits = Array.from(wrap.querySelectorAll('.qalam-find-hit button'));
        const scrollerOf = () => {
          const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
          if (!pane) return null;
          return Array.from(pane.querySelectorAll('*')).find((el) => el.scrollHeight > el.clientHeight + 40) || null;
        };
        const beforeTop = scrollerOf() ? Math.round(scrollerOf().scrollTop) : null;
        let jumped = null;
        if (hits.length) {
          const before = api.state().active;
          hits[0].click();
          await new Promise((r) => setTimeout(r, 600));
          const panes = Array.from(document.querySelectorAll('.qalam-tab-pane'));
          const visible = panes.filter((pane) => !pane.hidden);
          let methods = null;
          let selectedText = null;
          try {
            const editor = getEditor();
            methods = editor ? Object.keys(editor).filter((k) => /select|query|caret|match/i.test(k)) : null;
            if (editor && typeof editor.getSelectionRange === 'function') {
              const range = editor.getSelectionRange();
              selectedText = range ? JSON.stringify(range).slice(0, 240) : null;
            }
          } catch (err) {
            selectedText = `error: ${String(err)}`;
          }
          const after = scrollerOf();
          jumped = {
            before,
            after: api.state().active,
            visiblePanes: visible.length,
            firstPaneTop,
            dirtyAfterSearch,
            beforeTop,
            afterTop: after ? Math.round(after.scrollTop) : null,
            domSelection: String(window.getSelection() || ''),
            selectedText,
            methods,
          };
        }
        document.body.dataset.findalltest = JSON.stringify({
          docScopeCount,
          summary,
          hits: hits.length,
          jumped,
        });
      } catch (err) {
        document.body.dataset.findalltest = `error: ${String(err)}`;
      }
    }, 1600);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hooks: set a zoom, then prove a fresh run comes back at it. */
  const zoomProbe = () => {
    const editor = getEditor();
    const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
    const page = pane ? pane.querySelector('.docx-page') : null;
    const scroller = pane
      ? Array.from(pane.querySelectorAll('*')).find((el) => el.scrollHeight > el.clientHeight + 40)
      : null;
    let mode = null;
    let zoom = null;
    try {
      const raw = editor.getZoomMode ? editor.getZoomMode() : null;
      mode = raw ? raw.type === 'fit' ? `fit:${raw.fit}` : raw.type : null;
      zoom = editor.zoom ?? null;
    } catch (err) {
      mode = `error: ${String(err)}`;
    }
    return {
      mode,
      zoom,
      pageWidth: page ? Math.round(page.getBoundingClientRect().width) : null,
      paneWidth: scroller ? scroller.clientWidth : null,
      stored: (() => {
        try {
          return localStorage.getItem('warqly.zoom');
        } catch (err) {
          return null;
        }
      })(),
    };
  };

  useEffect(() => {
    if (!location.search.includes('autotest=zoomsave')) return undefined;
    const timer = setTimeout(() => {
      try {
        const initial = zoomProbe();
        const select = document.querySelector('.qalam-zoom select');
        const setValue = Object.getOwnPropertyDescriptor(window.HTMLSelectElement.prototype, 'value').set;
        setValue.call(select, '1.5');
        select.dispatchEvent(new Event('change', { bubbles: true }));
        setTimeout(() => {
          document.body.dataset.zoomtest = JSON.stringify({ initial, after: zoomProbe() });
        }, 500);
      } catch (err) {
        document.body.dataset.zoomtest = `error: ${String(err)}`;
      }
    }, 2200);
    return () => clearTimeout(timer);
  }, [getEditor]);

  useEffect(() => {
    if (!location.search.includes('autotest=zoomrestore')) return undefined;
    const timer = setTimeout(() => {
      try {
        document.body.dataset.zoomrestore = JSON.stringify(zoomProbe());
      } catch (err) {
        document.body.dataset.zoomrestore = `error: ${String(err)}`;
      }
    }, 2200);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: Contents on a document with no headings says so and leaves the document alone.
     It reads the dirty flag on either side of the click and never saves, because a save of its
     own would move the flag and hide the answer. */
  useEffect(() => {
    if (!location.search.includes('autotest=tocempty')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const api = window.__qalamTest;
        const editor = getEditor();
        const dirtyBefore = api.state().tabs.map((tab) => tab.dirty);
        const button = Array.from(document.querySelectorAll('button')).find(
          (item) => (item.textContent || '').trim() === t('app.toc')
        );
        if (!button) throw new Error('no contents button');
        if (!location.search.includes('noop=1')) button.click();
        await new Promise((r) => setTimeout(r, 600));
        const notice = document.querySelector('.qalam-notice');
        document.body.dataset.tocempty = JSON.stringify({
          notice: notice ? notice.textContent.trim() : null,
          dirtyBefore,
          dirtyAfter: api.state().tabs.map((tab) => tab.dirty),
          outline: editor && editor.getOutline ? editor.getOutline().length : null,
        });
      } catch (err) {
        document.body.dataset.tocempty = `error: ${String(err)}`;
      }
    }, 2200);
    return () => clearTimeout(timer);
  }, [getEditor, t]);

  /* Geometry of the page in the pane, for the width tests. */
  const zoomGeom = () => {
    const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
    const page = pane ? pane.querySelector('.docx-page') : null;
    const scroller = pane
      ? Array.from(pane.querySelectorAll('*')).find((el) => {
          if (el.clientWidth < 100) return false;
          const overflow = getComputedStyle(el).overflowX;
          return overflow === 'auto' || overflow === 'scroll';
        }) || Array.from(pane.querySelectorAll('*')).find((el) => el.scrollHeight > el.clientHeight + 40)
      : null;
    const pageBox = page ? page.getBoundingClientRect() : null;
    const scrollBox = scroller ? scroller.getBoundingClientRect() : null;
    let mode = null;
    try {
      const editor = getEditor();
      const raw = editor && editor.getZoomMode ? editor.getZoomMode() : null;
      mode = raw ? (raw.type === 'fit' ? `fit:${raw.fit}` : raw.type) : null;
    } catch (err) {
      mode = `error: ${String(err)}`;
    }
    return {
      windowWidth: window.innerWidth,
      paneWidth: pane ? Math.round(pane.getBoundingClientRect().width) : null,
      scrollerWidth: scroller ? scroller.clientWidth : null,
      pageWidth: pageBox ? Math.round(pageBox.width) : null,
      pageLeft: pageBox ? Math.round(pageBox.left) : null,
      pageRight: pageBox ? Math.round(pageBox.right) : null,
      fits: pageBox && scrollBox ? pageBox.left >= scrollBox.left - 1 && pageBox.right <= scrollBox.right + 1 : null,
      mode,
      zoomValue: (() => {
        try {
          const editor = getEditor();
          return editor && editor.getZoom ? editor.getZoom() : null;
        } catch (err) {
          return null;
        }
      })(),
    };
  };

  useEffect(() => {
    if (!location.search.includes('autotest=zoomgeom')) return undefined;
    const timer = setTimeout(() => {
      document.body.dataset.zoomgeom = JSON.stringify(zoomGeom());
    }, 2500);
    return () => clearTimeout(timer);
  }, [getEditor]);

  useEffect(() => {
    if (!location.search.includes('autotest=zoomfit')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const before = zoomGeom();
        const app = document.querySelector('.qalam-app');
        app.style.width = '900px';
        window.dispatchEvent(new Event('resize'));
        await new Promise((r) => setTimeout(r, 800));
        const narrow = zoomGeom();
        const narrowAfterEvent = narrow;
        app.style.width = '1600px';
        window.dispatchEvent(new Event('resize'));
        await new Promise((r) => setTimeout(r, 800));
        const wide = zoomGeom();
        const editor = getEditor();
        const methods = editor ? Object.keys(editor).filter((key) => /zoom/i.test(key)) : null;
        document.body.dataset.zoomfit = JSON.stringify({
          before,
          narrow,
          narrowAfterEvent,
          wide,
          resizes: document.body.dataset.zoomresizes || '0',
          methods,
        });
      } catch (err) {
        document.body.dataset.zoomfit = `error: ${String(err)}`;
      }
    }, 2500);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: ask the automation API a few questions and report what it says. */
  useEffect(() => {
    if (!location.search.includes('autotest=autoprobe')) return undefined;
    const timer = setTimeout(() => {
      const out = {};
      const editor = getEditor();
      if (!editor) {
        document.body.dataset.autoprobe = 'no editor';
        return;
      }
      let host = null;
      try {
        host = createBrowserAutomationHost(editor);
        out.capabilities = JSON.stringify(host.capabilities || null).slice(0, 200);
        const tryBatch = (name, operations) => {
          try {
            const answer = host.execute({ operations });
            out[name] = JSON.stringify(answer).slice(0, 400);
          } catch (err) {
            out[name] = `throw: ${String(err)}`;
          }
        };
        tryBatch('getBody', [{ op: 'getBody' }]);
        tryBatch('getDocument', [{ op: 'getDocument' }]);
        tryBatch('getParagraphsNoBody', [{ op: 'getParagraphs' }]);
      } catch (err) {
        out.host = String(err);
      } finally {
        if (host) host.dispose();
      }
      document.body.dataset.autoprobe = JSON.stringify(out);
    }, 2600);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: leave the insert menu open, for a picture of it. */
  useEffect(() => {
    if (!location.search.includes('autotest=menushot')) return undefined;
    const timer = setTimeout(() => {
      const toggle = document.querySelector('.qalam-insert > button');
      if (toggle) toggle.click();
    }, 2200);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: the three inserts, each saved, so the saved file can be read for what they wrote. */
  useEffect(() => {
    if (!location.search.includes('autotest=insert')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const editor = getEditor();
        if (!editor) throw new Error('no editor');
        const post = async (name) => {
          const saved = editor.save ? await editor.save() : null;
          if (saved) await fetch(`/save?name=${name}`, { method: 'POST', body: saved });
          return Boolean(saved);
        };
        const first = (editor.getParagraphs ? editor.getParagraphs() : [])[0];
        const scope = (editor.getSelectionRange() || {}).scope;
        if (first) {
          const at = { blockId: first.blockId, offset: 0 };
          editor.exec({ type: 'setSelection', range: { anchor: at, head: at, scope } });
        }
        const pagesBefore = (editor.getParagraphs ? editor.getParagraphs() : []).length;
        const steps = {};
        const click = async (index, name) => {
          if (!document.querySelector('.qalam-insert-menu')) {
            document.querySelector('.qalam-insert > button').click();
            await new Promise((r) => setTimeout(r, 200));
          }
          const items = Array.from(document.querySelectorAll('.qalam-insert-menu button'));
          if (!items[index]) throw new Error(`no menu item ${index} (${items.length} in the menu)`);
          items[index].click();
          await new Promise((r) => setTimeout(r, 600));
          steps[name] = await post(name);
        };
        await click(0, 'insert-1-pagebreak.docx');
        await click(1, 'insert-2-date.docx');
        await click(2, 'insert-3-rule.docx');
        document.body.dataset.insert = JSON.stringify({
          paragraphsBefore: pagesBefore,
          paragraphsAfter: (editor.getParagraphs ? editor.getParagraphs() : []).length,
          steps,
          notice: (document.querySelector('.qalam-notice') || {}).textContent || null,
          ruleError: window.__ruleError || null,
          ruleTrace: window.__ruleTrace || null,
        });
      } catch (err) {
        document.body.dataset.insert = `error: ${String(err)}`;
      }
    }, 2500);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: a cold start that lands in reading mode from what was stored last time. */
  useEffect(() => {
    if (!location.search.includes('autotest=readingcold')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const scroller = () => {
          const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
          if (!pane) return null;
          return (
            Array.from(pane.querySelectorAll('*')).find((el) => {
              if (el.clientWidth < 100) return false;
              const overflow = getComputedStyle(el).overflowX;
              return overflow === 'auto' || overflow === 'scroll';
            }) || null
          );
        };
        await new Promise((r) => setTimeout(r, 5000));
        const box = scroller();
        const api = window.__qalamTest;
        const first = api ? api.state().tabs[0] || {} : {};
        const name = first.path || first.name || null;
        let stored = null;
        try {
          stored = localStorage.getItem(`warqly.reading.pos.${name}`);
        } catch (err) {
          stored = null;
        }
        document.body.dataset.readingcold = JSON.stringify({
          reading: (() => {
            try {
              return localStorage.getItem('warqly.reading');
            } catch (err) {
              return null;
            }
          })(),
          name,
          stored,
          scrollTop: box ? Math.round(box.scrollTop) : null,
          maxScroll: box ? box.scrollHeight - box.clientHeight : null,
          toolsHidden: (() => {
            const el = document.querySelector('.qalam-actions');
            return el ? getComputedStyle(el).display : 'missing';
          })(),
        });
      } catch (err) {
        document.body.dataset.readingcold = `error: ${String(err)}`;
      }
    }, 1200);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: reading mode hides the tools, and the place the reader stopped comes back. */
  useEffect(() => {
    if (!location.search.includes('autotest=reading')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const shown = (selector) => {
          const el = document.querySelector(selector);
          if (!el) return 'missing';
          return getComputedStyle(el).display;
        };
        const scroller = () => {
          const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
          if (!pane) return null;
          return (
            Array.from(pane.querySelectorAll('*')).find((el) => {
              if (el.clientWidth < 100) return false;
              const overflow = getComputedStyle(el).overflowX;
              return overflow === 'auto' || overflow === 'scroll';
            }) || null
          );
        };
        const before = {
          actions: shown('.qalam-actions'),
          toolbar: shown('.docx-toolbar'),
          status: shown('.qalam-status'),
        };
        const enter = document.querySelector('.qalam-actions button[title]');
        const readButton = Array.from(document.querySelectorAll('.qalam-actions button')).find(
          (b) => (b.textContent || '').trim() === t('app.reading')
        );
        if (!readButton) throw new Error('no reading button');
        readButton.click();
        await new Promise((r) => setTimeout(r, 900));
        const during = {
          actions: shown('.qalam-actions'),
          toolbar: shown('.docx-toolbar'),
          status: shown('.qalam-status'),
          exit: shown('.qalam-reading-exit'),
        };
        const box = scroller();
        if (box) box.scrollTop = 4200;
        await new Promise((r) => setTimeout(r, 900));
        const stopped = box ? Math.round(box.scrollTop) : null;
        const exitButton = document.querySelector('.qalam-reading-exit');
        if (exitButton) exitButton.click();
        await new Promise((r) => setTimeout(r, 500));
        const after = {
          actions: shown('.qalam-actions'),
          toolbar: shown('.docx-toolbar'),
          scrollTop: box ? Math.round(box.scrollTop) : null,
        };
        const readAgain = Array.from(document.querySelectorAll('.qalam-actions button')).find(
          (b) => (b.textContent || '').trim() === t('app.reading')
        );
        if (readAgain) readAgain.click();
        await new Promise((r) => setTimeout(r, 1200));
        const restored = scroller() ? Math.round(scroller().scrollTop) : null;
        document.body.dataset.reading = JSON.stringify({
          before,
          during,
          stopped,
          after,
          restored,
          stored: (() => {
            try {
              return localStorage.getItem('warqly.reading');
            } catch (err) {
              return null;
            }
          })(),
          storedPlace: (() => {
            try {
              const tab = window.__qalamTest ? window.__qalamTest.state().tabs[0] : null;
              const key = tab ? tab.path || tab.name : null;
              return key ? localStorage.getItem(`warqly.reading.pos.${key}`) : null;
            } catch (err) {
              return null;
            }
          })(),
          dirty: window.__qalamTest ? window.__qalamTest.state().tabs.map((tab) => tab.dirty) : null,
        });
      } catch (err) {
        document.body.dataset.reading = `error: ${String(err)}`;
      }
    }, 2500);
    return () => clearTimeout(timer);
  }, [getEditor, t]);

  const refreshStats = useCallback(() => {
    setStats(countStats(getEditor()));
  }, [getEditor]);

  const scheduleStats = useCallback(() => {
    clearTimeout(statsTimer.current);
    statsTimer.current = setTimeout(refreshStats, 300);
  }, [refreshStats]);

  const patchTab = useCallback((id, patch) => {
    setTabs((list) => list.map((t) => (t.id === id ? { ...t, ...patch } : t)));
  }, []);

  const markDirty = useCallback(
    (value, id) => {
      const target = id || activeIdRef.current;
      patchTab(target, { dirty: value });
    },
    [patchTab]
  );

  /* Table of contents: a real TOC field, generated from the document's headings, so Word can
     refresh it itself. Inserting into a document that already has one refreshes it instead,
     which is what the editor asks for rather than a second TOC. */
  const insertTableOfContents = useCallback(() => {
    const editor = getEditor();
    if (!editor || !editor.exec) return;
    /* A document with no headings gets no contents: Word would insert an empty field, but an
       empty field is a change the reader has to notice and then undo, and it says nothing. */
    let headings = null;
    try {
      headings = typeof editor.getOutline === 'function' ? editor.getOutline() : null;
    } catch (err) {
      headings = null;
    }
    if (Array.isArray(headings) && headings.length === 0) {
      setNotice({ text: t('toc.none') });
      return;
    }
    let result;
    try {
      result = editor.exec({ type: 'insertToc' });
    } catch (err) {
      setNotice({ text: t('toc.failed') });
      return;
    }
    if (result && result.ok === false) {
      const refreshed = editor.exec({ type: 'refreshToc', mode: 'entire' });
      if (!refreshed || refreshed.ok === false) {
        setNotice({ text: t('toc.failed') });
        return;
      }
      if (refreshed.changed) {
        armedRef.current.set(activeId, true);
        revisionRef.current += 1;
        markDirty(true, activeId);
      }
      setNotice({ text: t('toc.refreshed') });
      return;
    }
    if (result && result.changed) {
      armedRef.current.set(activeId, true);
      revisionRef.current += 1;
      markDirty(true, activeId);
    }
    setNotice({ text: t('toc.inserted') });
  }, [activeId, getEditor, markDirty, setNotice, t]);

  /* Reading mode: the tools go away, and the place the reader stopped is kept per document.
     The position is a scroll offset in the page column, which is what "where I stopped" means
     to a reader; it is saved while reading and put back when the mode opens again. */
  const [reading, setReading] = useState(() => {
    try {
      return localStorage.getItem('warqly.reading') === '1';
    } catch (err) {
      return false;
    }
  });
  const readingKey = (tab) => `warqly.reading.pos.${(tab && (tab.path || tab.name)) || 'untitled'}`;
  const pageScroller = () => {
    const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
    if (!pane) return null;
    return (
      Array.from(pane.querySelectorAll('*')).find((el) => {
        if (el.clientWidth < 100) return false;
        const overflow = getComputedStyle(el).overflowX;
        return overflow === 'auto' || overflow === 'scroll';
      }) || null
    );
  };
  /* Keys whose stored place has not been put back yet. A document that arrives from the shell
     gets its tab created with the page at the top, and anything that saves in that window would
     write 0 over the real place - which is exactly how 0.8.3 lost it. */
  const restorePendingKeys = useRef(new Set());
  const rememberReadingPlace = useCallback(() => {
    const scroller = pageScroller();
    const tab = tabsRef.current.find((item) => item.id === activeIdRef.current);
    if (!scroller || !tab) return;
    const key = readingKey(tab);
    if (restorePendingKeys.current.has(key)) return;
    const value = Math.round(scroller.scrollTop);
    let stored = null;
    try {
      stored = localStorage.getItem(key);
    } catch (err) {
      return;
    }
    /* A stored 0 is "no place", not a place to write over: only a real scroll sets one. */
    if (value === 0 && !(Number(stored) > 0)) return;
    try {
      localStorage.setItem(key, String(value));
    } catch (err) {
      /* storage off: reading still works, it just forgets */
    }
  }, []);
  /* The page is laid out page by page after the tools leave, so the scroll height grows for a
     while. Restoring before it stops clamps to the small maximum that exists at that moment, and
     a save afterwards would write that clamp over the real place. So: wait until the height has
     stopped changing and the stored place is reachable, and hold saving off until then. */
  const restoreReadingPlace = useCallback(() => {
    const tab = tabsRef.current.find((item) => item.id === activeIdRef.current);
    if (!tab) return;
    let saved = 0;
    try {
      saved = Number(localStorage.getItem(readingKey(tab)) || 0);
    } catch (err) {
      saved = 0;
    }
    const key = readingKey(tab);
    if (!(saved > 0)) {
      restorePendingKeys.current.delete(key);
      return;
    }
    restorePendingKeys.current.add(key);
    let tries = 0;
    let lastHeight = -1;
    let stable = 0;
    const step = () => {
      tries += 1;
      const scroller = pageScroller();
      if (!scroller) {
        if (tries < 40) setTimeout(step, 150);
        else restorePendingKeys.current.delete(key);
        return;
      }
      if (scroller.scrollHeight === lastHeight) stable += 1;
      else {
        stable = 0;
        lastHeight = scroller.scrollHeight;
      }
      const reachable = scroller.scrollHeight - scroller.clientHeight >= saved;
      if (reachable && stable >= 1) {
        scroller.scrollTop = saved;
        if (Math.abs(scroller.scrollTop - saved) <= 2) {
          restorePendingKeys.current.delete(key);
          return;
        }
      }
      if (tries >= 40) {
        /* The document really is shorter than the stored place: keep the closest it can show,
           and let saving resume from there. */
        scroller.scrollTop = Math.min(saved, scroller.scrollHeight - scroller.clientHeight);
        restorePendingKeys.current.delete(key);
        return;
      }
      setTimeout(step, 120);
    };
    step();
  }, []);
  const toggleReading = useCallback(
    (next) => {
      const value = typeof next === 'boolean' ? next : !reading;
      if (value) {
        setReading(true);
        try {
          localStorage.setItem('warqly.reading', '1');
        } catch (err) {
          /* ignore */
        }
      } else {
        rememberReadingPlace();
        setReading(false);
        try {
          localStorage.setItem('warqly.reading', '0');
        } catch (err) {
          /* ignore */
        }
      }
    },
    [reading, rememberReadingPlace]
  );

  useEffect(() => {
    if (!reading) return undefined;
    restoreReadingPlace();
    let saveTimer = null;
    const onScroll = () => {
      const tab = tabsRef.current.find((item) => item.id === activeIdRef.current);
      if (!tab || restorePendingKeys.current.has(readingKey(tab))) return;
      if (saveTimer) clearTimeout(saveTimer);
      saveTimer = setTimeout(rememberReadingPlace, 400);
    };
    const scroller = pageScroller();
    if (scroller) scroller.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      if (saveTimer) clearTimeout(saveTimer);
      if (scroller) scroller.removeEventListener('scroll', onScroll);
      /* No save here: this cleanup also runs when the active document changes, and a document
         that has just arrived is at the top of its page. Saving on the way out is what wrote a
         clamped or zero place over a real one. */
    };
  }, [reading, activeId, rememberReadingPlace, restoreReadingPlace]);

  /* Insert: a page break, today's date, or a horizontal rule, at the caret.
     The date is written as TEXT, not as a DATE field: a field would show a different day every
     time the file is opened, which changes what the document says after it was saved. */
  const [insertOpen, setInsertOpen] = useState(false);

  /* A rule in Word is an empty paragraph carrying a bottom border, and the engine has no command
     that writes one. Its automation API does, but it names paragraphs with handles it mints, and
     nothing published goes from the caret to a handle. So: mark the spot with an invisible
     character, ask the automation API which paragraph holds that mark, put the border on it, and
     take the mark away again. If any step fails the mark is removed and the document is left as
     it was. */
  const RULE_MARK = '\u200b';
  const insertRuleWith = (editor) => {
    const removeMark = () => {
      try {
        const found = editor.findMatches ? editor.findMatches(RULE_MARK) || [] : [];
        if (found.length) editor.exec({ type: 'replaceMatch', match: found[0], text: '' });
      } catch (err) {
        /* nothing left to clean up */
      }
    };
    let host = null;
    try {
      editor.exec({ type: 'splitParagraph' });
      const marked = editor.exec({ type: 'insertText', text: RULE_MARK });
      if (!marked || marked.ok === false) throw new Error('the mark was refused');
      host = createBrowserAutomationHost(editor);
      const run = (operations) => {
        const answer = host.execute({ operations });
        if (!answer || !answer.ok) {
          const why = answer && answer.results
            ? answer.results.map((item) => (item.error ? item.error.code || item.error.message : 'ok')).join(',')
            : 'no answer';
          throw new Error(`automation refused: ${why}`);
        }
        return answer.results.map((item) => (item.status === 'ok' ? item.value : null));
      };
      const firstOf = (value) => {
        if (!value) return null;
        if (Array.isArray(value)) return value[0] || null;
        for (const key of ['paragraphs', 'spans', 'matches', 'items', 'results', 'value']) {
          if (Array.isArray(value[key])) return value[key][0] || null;
        }
        return value;
      };
      const trace = (window.__ruleTrace = window.__ruleTrace || {});
      const handleOf = (value) => {
        if (!value) return null;
        if (Array.isArray(value)) return handleOf(value[0]);
        if (value.handle) return value.handle;
        for (const key of ['handles', 'paragraphs', 'matches', 'items', 'results', 'value']) {
          if (Array.isArray(value[key])) return handleOf(value[key][0]);
        }
        return value;
      };
      const spanOf = (value) => {
        if (!value) return null;
        if (Array.isArray(value)) return value[0] || null;
        if (Array.isArray(value.spans)) return value.spans[0] || null;
        return value;
      };
      const [docValue] = run([{ op: 'getDocument' }]);
      const documentHandle = handleOf(docValue);
      trace.document = JSON.stringify(docValue).slice(0, 200);
      if (!documentHandle) throw new Error('no document handle');
      const [bodyValue] = run([{ op: 'getBody', document: documentHandle }]);
      const body = handleOf(bodyValue);
      trace.body = JSON.stringify(bodyValue).slice(0, 200);
      if (!body) throw new Error('no body handle');
      const [spanValue] = run([{ op: 'search', scope: { body }, text: RULE_MARK }]);
      const span = spanOf(spanValue);
      trace.span = JSON.stringify(spanValue).slice(0, 200);
      if (!span) throw new Error('the mark was not found');
      const [paragraphValue] = run([{ op: 'getSpanParagraphs', span }]);
      const paragraph = handleOf(paragraphValue);
      trace.paragraph = JSON.stringify(paragraphValue).slice(0, 200);
      if (!paragraph) throw new Error('no paragraph for the mark');
      /* Word puts its line on a new empty paragraph below the text, so this asks the API for
         exactly that paragraph and borders it, instead of bordering the text's own paragraph. */
      const [madeValue] = run([
        { op: 'insertParagraph', anchor: { paragraph }, where: 'after', text: '' },
      ]);
      trace.made = JSON.stringify(madeValue).slice(0, 240);
      const ruleParagraph = handleOf(madeValue) || paragraph;
      const borders = [
        { edge: 'bottom', property: 'isVisible', value: true },
        { edge: 'bottom', property: 'lineStyle', value: 'Single' },
        { edge: 'bottom', property: 'lineWidth', value: 'Pt075' },
        { edge: 'bottom', property: 'color', value: '#000000' },
      ];
      run([
        { op: 'setParagraphFormat', paragraph: { paragraph: ruleParagraph }, format: { borders } },
        { op: 'replaceSpan', span, text: '' },
      ]);
      return { ok: true, changed: true };
    } catch (err) {
      removeMark();
      window.__ruleError = String(err);
      return { ok: false };
    } finally {
      if (host) host.dispose();
    }
  };
  const insertAtCaret = useCallback(
    (kind) => {
      const editor = getEditor();
      if (!editor || !editor.exec) return;
      let result = null;
      try {
        if (kind === 'pageBreak') {
          result = editor.exec({ type: 'insertBreak', kind: 'page' });
        } else if (kind === 'rule') {
          result = insertRuleWith(editor);
        } else if (kind === 'date') {
          const text = new Intl.DateTimeFormat(lang === 'ar' ? 'ar-EG' : 'en-GB', {
            day: 'numeric',
            month: 'long',
            year: 'numeric',
          }).format(new Date());
          result = editor.exec({ type: 'insertText', text });
        }
      } catch (err) {
        result = null;
      }
      if (!result || result.ok === false) {
        setNotice({ text: t('insert.failed') });
        return;
      }
      if (result.changed) {
        armedRef.current.set(activeId, true);
        revisionRef.current += 1;
        markDirty(true, activeId);
        scheduleStats();
      }
      setNotice({ text: t(`insert.done.${kind}`) });
      setInsertOpen(false);
    },
    [activeId, getEditor, lang, markDirty, scheduleStats, setNotice, t]
  );

  /* Page setup: read the open section when the dialog opens, write it back through the editor. */
  const openPageSetup = useCallback(() => {
    const editor = editorsRef.current.get(activeId);
    const current = editor && editor.getPageSetup ? editor.getPageSetup() : null;
    setSetupState(current);
    setSetupOpen(true);
  }, [activeId]);

  const applyPageSetup = useCallback(
    (values) => {
      const editor = editorsRef.current.get(activeId);
      if (!editor || !editor.exec) return;
      let result;
      try {
        result = editor.exec({ type: 'setPageSetup', ...values });
      } catch (err) {
        setNotice({ text: t('setup.failed') });
        return;
      }
      if (!result || result.ok === false) {
        setNotice({ text: t('setup.failed') });
        return;
      }
      /* Page setup changes no text, so the first-edit check cannot see it: this IS an edit. */
      if (result.changed) {
        armedRef.current.set(activeId, true);
        revisionRef.current += 1;
        markDirty(true, activeId);
        scheduleStats();
      }
      setSetupOpen(false);
      setNotice({ text: t('setup.done') });
    },
    [activeId, markDirty, scheduleStats, setNotice, t]
  );

  /* A change before the document is armed is real only if the text differs from what was
     loaded. If the baseline is not there yet the check runs again rather than giving up. */
  const checkFirstEdit = useCallback((tabId) => {
    const editor = editorsRef.current.get(tabId);
    if (!editor) return;
    const readText = () => {
      const paragraphs = editor.getParagraphs ? editor.getParagraphs() : [];
      return paragraphs.map((p) => p.acceptedText ?? p.text ?? '').join('\n');
    };
    let baseline = baselineRef.current.get(tabId);
    try {
      if (baseline === undefined) {
        baseline = readText();
        baselineRef.current.set(tabId, baseline);
      }
      const current = readText();
      if (current !== baseline) {
        armedRef.current.set(tabId, true);
        revisionRef.current += 1;
        markDirty(true, tabId);
        if (tabId === activeIdRef.current) scheduleStats();
      }
    } catch (err) {
      setTimeout(() => checkFirstEdit(tabId), 200);
    }
  }, [markDirty, scheduleStats]);

  /* The shell needs one answer for the whole window: dirty if ANY tab is. */
  useEffect(() => {
    if (api.setDirty) api.setDirty(tabs.some((t) => t.dirty));
  }, [tabs]);

  useEffect(() => {
    if (!notice) return undefined;
    const timer = setTimeout(() => setNotice(null), notice.kind === 'error' ? 12000 : 4000);
    return () => clearTimeout(timer);
  }, [notice]);

  const confirmInApp = useCallback(
    (message) =>
      new Promise((resolve) => {
        setAsk({ message, resolve });
      }),
    []
  );

  const rejectOpen = useCallback(
    (reason) => {
      setNotice({ kind: 'error', text: reason });
      setStatus(t('status.openFailed'));
    },
    [setNotice]
  );

  const watchOpenResult = useCallback(
    (name) => {
      setTimeout(() => {
        const editor = getEditor();
        if (!editor || !editor.snapshot) return;
        let failure = null;
        try {
          const snap = editor.snapshot();
          failure = snap && (snap.openFailure || snap.parseError);
        } catch (err) {
          failure = null;
        }
        if (failure) {
          const code = failure.code || failure;
          setNotice({
            kind: 'error',
            text: `${t('notice.openFailed')}: ${name} (${code}). ${t('notice.openFailedCode')}`,
          });
        }
      }, 3000);
    },
    [getEditor, setNotice]
  );

  /* Every document is opened through here, so the right-to-left list fix applies once. */
  /* The bytes that reach the disk: whatever the editor produced, minus the rendering-only
     indents this app added when it opened the document. */
  const bytesForDisk = useCallback((tab, buf) => {
    // Nothing was edited since the last write: hand back exactly what that write produced,
    // or the file that was opened if there has not been one yet.
    if (tab && !tab.dirty) {
      const held = tab.savedBytes || tab.bytes;
      if (held) return held instanceof Uint8Array ? held : new Uint8Array(held);
    }
    return new Uint8Array(buf);
  }, []);

  /* The document is opened exactly as it is. Nothing done to make the page look right is
     allowed to reach the file, so there is nothing to undo on the way out. */
  /* What a completed save does to the tab: the written bytes become the document this tab
     holds, and the tab is clean only if nothing was typed while the save ran. */
  const commitSave = useCallback((tabId, written, path, name, revisionAtSave) => {
    setTabs((list) =>
      list.map((item) => {
        if (item.id !== tabId) return item;
        // `bytes` is the editor's own document: replacing it would reload the editor and
        // mark the tab dirty again. The written copy lives beside it instead.
        const next = {
          ...item,
          savedBytes: written,
          path: path ?? item.path,
          name: name ?? item.name,
        };
        if (revisionRef.current === revisionAtSave) next.dirty = false;
        return next;
      })
    );
  }, []);

  const prepareDocument = useCallback((bytes) => ({ bytes, added: null }), []);

  const addTabWithDocument = useCallback(
    (doc) => {
      if (doc.path) {
        const existing = tabsRef.current.find(
          (t) => t.path && t.path.toLowerCase() === doc.path.toLowerCase()
        );
        if (existing) {
          setActiveId(existing.id);
          activeIdRef.current = existing.id;
          setNotice({ kind: 'info', text: `«${existing.name}» ${t('notice.alreadyOpen')}` });
          return existing;
        }
      }
      tabSeq += 1;
      const prepared = prepareDocument(doc.bytes);
      const tab = {
        id: `tab-${tabSeq}`,
        // The file exactly as it was opened. It is only ever handed back to the disk for a
        // document with no edits, and it must never be pushed back into the editor as its
        // document: reloading the editor from here would discard every edit made since.
        bytes: prepared.bytes,
        rtlAdded: prepared.added,
        path: doc.path || null,
        name: doc.name || `${t('status.newDoc')}.docx`,
        dirty: false,
      };
      /* A document arriving with a remembered place is "restoring" from this moment, before any
         effect runs, so nothing can save the top of the page over the place it is about to go. */
      try {
        const key = readingKey(tab);
        if (Number(localStorage.getItem(key) || 0) > 0) restorePendingKeys.current.add(key);
      } catch (err) {
        /* storage off: nothing to protect */
      }
      setTabs((list) => {
        const onlyTab = list.length === 1 ? list[0] : null;
        const isPristineBlank = onlyTab && !onlyTab.dirty && !onlyTab.path && onlyTab.blank;
        return isPristineBlank ? [tab] : [...list, tab];
      });
      setActiveId(tab.id);
      activeIdRef.current = tab.id;
      return tab;
    },
    []
  );

  const openFile = useCallback(async () => {
    const res = await api.open();
    if (!res || res.canceled) return;
    const bytes = new Uint8Array(res.bytes);
    const check = preflight(bytes);
    if (!check.ok) {
      rejectOpen(check.message);
      return;
    }
    setBusy(true);
    addTabWithDocument({ bytes, path: res.path, name: res.name });
    setStatus(`${t('status.opened')} ${res.name || ''}`);
    watchOpenResult(res.name || '');
    setTimeout(() => {
      setBusy(false);
      refreshStats();
    }, 900);
  }, [addTabWithDocument, refreshStats, rejectOpen, watchOpenResult]);

  const newFile = useCallback(() => {
    const tab = blankTab(`${t('app.new')}.docx`);
    setTabs((list) => [...list, tab]);
    setActiveId(tab.id);
    activeIdRef.current = tab.id;
    setStatus(t('status.newDoc'));
    setTimeout(refreshStats, 500);
  }, [refreshStats]);

  const closeTab = useCallback(
    async (id) => {
      const tab = tabsRef.current.find((t) => t.id === id);
      if (!tab) return;
      if (tab.dirty) {
        const ok = await confirmInApp(`«${tab.name}» — ${t('confirm.closeTab')}`);
        if (!ok) return;
      }
      setTabs((list) => {
        const next = list.filter((t) => t.id !== id);
        if (!next.length) {
          const fresh = blankTab(`${t('app.new')}.docx`);
          setActiveId(fresh.id);
          activeIdRef.current = fresh.id;
          return [fresh];
        }
        if (id === activeIdRef.current) {
          setActiveId(next[next.length - 1].id);
          activeIdRef.current = next[next.length - 1].id;
        }
        return next;
      });
      editorsRef.current.delete(id);
      setTimeout(refreshStats, 300);
    },
    [confirmInApp, refreshStats]
  );

  const selectTab = useCallback(
    (id) => {
      setActiveId(id);
      activeIdRef.current = id;
      const tab = tabsRef.current.find((t) => t.id === id);
      if (tab && api.setDirty) api.setDirty(tab.dirty);
      setTimeout(refreshStats, 200);
    },
    [refreshStats]
  );

  const runSlot = useCallback(
    (slot) => {
      const editor = getEditor();
      if (!editor) return false;
      try {
        const command = commandForSlot(slot);
        if (!command) return false;
        editor.exec(command);
        return true;
      } catch (err) {
        setNotice({ kind: 'error', text: t('notice.commandUnavailable') });
        return false;
      }
    },
    [getEditor, setNotice]
  );

  const openTemplate = useCallback(
    async (file, label) => {
      try {
        const res = await fetch(`./templates/${file}`);
        if (!res.ok) throw new Error('missing');
        const bytes = new Uint8Array(await res.arrayBuffer());
        addTabWithDocument({ bytes, path: null, name: label });
        setTemplatesOpen(false);
        setStatus(`${t('status.template')}: ${label}`);
        setTimeout(refreshStats, 900);
      } catch (err) {
        setNotice({ kind: 'error', text: t('notice.templateFailed') });
      }
    },
    [addTabWithDocument, refreshStats, setNotice]
  );

  const saveFile = useCallback(
    async (saveAs) => {
      const editor = getEditor();
      const tab = tabsRef.current.find((t) => t.id === activeIdRef.current);
      if (!editor || !tab) return false;
      setBusy(true);
      const revisionAtSave = revisionRef.current;
      try {
        const buf = await editor.save();
        const bytes = bytesForDisk(tab, buf);
        const target = saveAs ? null : tab.path;
        const res = await api.save({
          path: target,
          bytes,
          suggestedName: tab.name || `${t('status.newDoc')}.docx`,
        });
        if (!res || res.canceled) {
          if (res && res.error) {
            setNotice({ kind: 'error', text: `${t('notice.saveFailed')}: ${res.error}` });
            setStatus(t('status.saveFailed'));
          }
          if (api.reportSaveResult) api.reportSaveResult(false);
          return false;
        }
        commitSave(tab.id, bytes, res.path, res.name, revisionAtSave);
        clearShadow(shadowKey(tab));
        setStatus(t('status.saved'));
        if (api.reportSaveResult) api.reportSaveResult(true);
        return true;
      } catch (err) {
        setNotice({ kind: 'error', text: `${t('notice.saveFailed')}: ${err && err.message ? err.message : ''}` });
        setStatus(t('status.saveFailed'));
        if (api.reportSaveResult) api.reportSaveResult(false);
        return false;
      } finally {
        setBusy(false);
      }
    },
    [getEditor, patchTab, setNotice]
  );

  const exportPdf = useCallback(async () => {
    const editor = getEditor();
    const tab = tabsRef.current.find((t) => t.id === activeIdRef.current);
    if (!editor || !tab) return;
    setBusy(true);
    setStatus(t('status.pdfWorking'));
    try {
      const size = preparePrint(editor);
      await new Promise((r) => setTimeout(r, 350));
      const base = (tab.name || 'document.docx').replace(/\.docx$/i, '');
      const res = await api.exportPdf({
        suggestedName: `${base}.pdf`,
        pageWidthInches: size ? size.pageW / 96 : undefined,
        pageHeightInches: size ? size.pageH / 96 : undefined,
      });
      if (res && !res.canceled) setStatus(t('status.pdfDone'));
      else if (res && res.error) {
        setNotice({ kind: 'error', text: 'تصدير PDF فشل: ' + res.error });
        setStatus(t('status.pdfFailed'));
      }
    } catch (err) {
      setNotice({ kind: 'error', text: t('notice.pdfFailed') });
      setStatus(t('status.pdfFailed'));
    } finally {
      cleanupPrint();
      setBusy(false);
    }
  }, [getEditor, setNotice]);

  const exportAs = useCallback(
    async (kind) => {
      const editor = getEditor();
      const tab = tabsRef.current.find((t) => t.id === activeIdRef.current);
      if (!editor || !tab) return;
      setBusy(true);
      try {
        const base = (tab.name || 'document.docx').replace(/\.docx$/i, '');
        if (kind === 'print') {
          preparePrint(editor);
          await new Promise((r) => setTimeout(r, 300));
          // Tearing the print view down here would hand the print job blank pages:
          // ShowPrintUI returns immediately. Clean up when printing is actually finished.
          const done = () => {
            window.removeEventListener('afterprint', done);
            cleanupPrint();
          };
          window.addEventListener('afterprint', done);
          setTimeout(done, 120000);
          const res = await api.print();
          setStatus(res && res.ok === false ? t('status.printFailed') : t('status.printOpened'));
          return;
        }
        const buf = await editor.save();
        const isMd = kind === 'md';
        const { markdown, html, media } = convertDocx(new Uint8Array(buf), `${base}.${isMd ? 'md' : 'html'}`);
        const text = isMd ? markdown : html;
        const res = await api.saveExport({
          dataB64: bytesToB64(new TextEncoder().encode(text)),
          suggestedName: `${base}.${isMd ? 'md' : 'html'}`,
          kind,
          media: (media || []).map((file) => ({
            name: file.name,
            dataB64: bytesToB64(file.bytes),
          })),
        });
        if (res && !res.canceled) setStatus(isMd ? t('status.mdDone') : t('status.htmlDone'));
        else if (res && res.error) setNotice({ kind: 'error', text: `${t('notice.exportFailed')}: ${res.error}` });
      } catch (err) {
        setNotice({ kind: 'error', text: t('notice.exportFailed') });
      } finally {
        setBusy(false);
      }
    },
    [getEditor, setNotice]
  );

  /* Spell checking: ask the shell which words it does not know, then underline them. */
  const runSpelling = useCallback(async () => {
    const editor = getEditor();
    if (!editor || !spellOn || !spellAvailable()) return;
    try {
      const paragraphs = editor.getParagraphs ? editor.getParagraphs() : [];
      const items = [];
      const byKey = new Map();
      const cache = spellCacheRef.current;
      const nextCache = new Map();
      paragraphs.forEach((paragraph, index) => {
        const text = paragraph.acceptedText ?? paragraph.text ?? '';
        if (!text || text.length < 2) return;
        const key = String(index);
        byKey.set(key, paragraph);
        // Only paragraphs whose text changed go to the shell; the rest reuse the last answer.
        const previous = cache.get(key);
        if (previous && previous.text === text) {
          nextCache.set(key, previous);
        } else {
          items.push({ key, text });
          nextCache.set(key, { text, result: null });
        }
      });
      spellCacheRef.current = nextCache;

      const answer = items.length ? await checkParagraphs(items) : { ok: true, results: [] };
      if (!answer.ok) {
        setSpellReady(false);
        return;
      }
      for (const result of answer.results) {
        const entry = spellCacheRef.current.get(result.key);
        if (entry) entry.result = result;
      }
      const merged = [];
      for (const entry of spellCacheRef.current.values()) {
        if (entry.result) merged.push(entry.result);
      }
      answer.results = merged;

      const ranges = [];
      const found = new Map();
      for (const result of answer.results) {
        const paragraph = byKey.get(result.key);
        if (!paragraph) continue;
        const source = String(paragraph.acceptedText ?? paragraph.text ?? '');
        for (const [start, length] of result.spans || []) {
          const word = source.slice(start, start + length);
          if (ignoredRef.current.has(word)) continue;
          try {
            for (const range of acceptedTextRanges(paragraph, start, start + length)) {
              ranges.push({ ...range, word, kind: 'spelling' });
            }
          } catch (err) {
            /* a range that cannot be placed is skipped */
          }
        }
        (result.words || []).forEach((word) => {
          if (!ignoredRef.current.has(word)) found.set(word, (found.get(word) || 0) + 1);
        });
      }
      const total = [...found.values()].reduce((a, b) => a + b, 0);
      setSpellWords(
        [...found.entries()]
          .sort((a, b) => b[1] - a[1])
          .slice(0, 40)
          .map(([word, count]) => ({ word, count }))
      );

      editor.setHighlights('spelling', ranges);
      setSpellReady(true);
      setSpellCount(total);
      document.body.dataset.spelling = String(total);
    } catch (err) {
      setSpellCount(0);
    }
  }, [getEditor, spellOn]);

  useEffect(() => {
    const editor = getEditor();
    if (!spellOn) {
      if (editor && editor.setHighlights) editor.setHighlights('spelling', []);
      setSpellCount(0);
      return undefined;
    }
    let cancelled = false;
    runSpelling();
    const timer = setInterval(() => {
      if (!cancelled) runSpelling();
    }, 3000);
    return () => {
      cancelled = true;
      clearInterval(timer);
    };
  }, [getEditor, runSpelling, spellOn]);

  const refreshUserWords = useCallback(async () => {
    if (!spellAvailable()) return;
    const ar = await userDictionary({ action: 'list', language: 'ar' });
    const en = await userDictionary({ action: 'list', language: 'en' });
    setUserWords({ ar: ar.words || [], en: en.words || [] });
    setUserWordsPath(ar.path || en.path || '');
  }, []);

  const ignoreWord = useCallback(
    (word) => {
      ignoredRef.current.add(word);
      setSpellWords((list) => list.filter((entry) => entry.word !== word));
      runSpelling();
    },
    [runSpelling]
  );

  const addWord = useCallback(
    async (word) => {
      const language = /[\u0621-\u064A]/.test(word) ? 'ar' : 'en';
      await userDictionary({ action: 'add', language, word });
      ignoredRef.current.add(word);
      setSpellWords((list) => list.filter((entry) => entry.word !== word));
      await refreshUserWords();
      runSpelling();
    },
    [refreshUserWords, runSpelling]
  );

  const removeUserWord = useCallback(
    async (language, word) => {
      await userDictionary({ action: 'remove', language, word });
      ignoredRef.current.delete(word);
      await refreshUserWords();
      runSpelling();
    },
    [refreshUserWords, runSpelling]
  );

  useEffect(() => {
    if (spellOn) refreshUserWords();
  }, [refreshUserWords, spellOn]);

  /* A shadow copy per document, so several open documents all survive a crash. */
  useEffect(() => {
    const timer = setInterval(async () => {
      for (const tab of tabsRef.current) {
        if (!tab.dirty) continue;
        const editor = editorsRef.current.get(tab.id);
        if (!editor) continue;
        try {
          const buf = await editor.save();
          const saved = await writeShadow(shadowKey(tab), {
            bytes: new Uint8Array(buf),
            name: tab.name,
            path: tab.path,
            savedAt: Date.now(),
          });
          if (saved) document.body.dataset.autosave = String(Date.now());
        } catch (err) {
          /* a failed shadow copy must never interrupt typing */
        }
      }
    }, 30000);
    return () => clearInterval(timer);
  }, []);

  /* On launch, offer back a copy that was never saved. */
  useEffect(() => {
    let alive = true;
    (async () => {
      const shadows = await readShadows();
      if (!alive || !shadows.length) return;
      setRecovery(shadows);
    })();
    return () => {
      alive = false;
    };
  }, []);

  const restoreShadow = useCallback(() => {
    const shadows = recovery || [];
    for (const shadow of shadows) {
      addTabWithDocument({
        bytes: new Uint8Array(shadow.bytes),
        path: shadow.path,
        name: shadow.name || 'مستند مسترجع.docx',
      });
      markDirty(true);
      clearShadow(shadow.key);
    }
    setRecovery(null);
    setStatus(t('status.restored'));
    setNotice({ kind: 'info', text: t('notice.savedRestore') });
    setTimeout(refreshStats, 1200);
  }, [addTabWithDocument, markDirty, recovery, refreshStats, setNotice]);

  const discardShadow = useCallback(() => {
    const shadows = recovery || [];
    for (const shadow of shadows) clearShadow(shadow.key);
    setRecovery(null);
    setStatus(t('status.shadowsCleared'));
  }, [recovery]);

  /*
   * Word's own keys. Each one is taken in the capture phase and stopped there, so the
   * editor never sees the same key and applies the action twice.
   */
  useEffect(() => {
    const onKey = (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const k = e.key.toLowerCase();
      const shift = e.shiftKey;
      const counts = (window.__shortcutCounts = window.__shortcutCounts || {});
      counts[k] = (counts[k] || 0) + 1;
      const take = () => {
        e.preventDefault();
        e.stopPropagation();
      };

      if (k === 'b') {
        take();
        runSlot('text.bold');
      } else if (k === 'i') {
        take();
        runSlot('text.italic');
      } else if (k === 'u') {
        take();
        runSlot('text.underline');
      } else if (k === 'z') {
        take();
        runSlot(shift ? 'history.redo' : 'history.undo');
      } else if (k === 'y') {
        take();
        runSlot('history.redo');
      } else if (k === 'a') {
        take();
        const editor = getEditor();
        if (editor) {
          try {
            editor.exec({ type: 'selectAll' });
          } catch (err) {
            /* nothing to select */
          }
        }
      } else if (k === 's') {
        take();
        saveFile(shift);
      } else if (k === 'o') {
        take();
        openFile();
      } else if (k === 'n') {
        take();
        newFile();
      } else if (k === 'w') {
        take();
        closeTab(activeIdRef.current);
      } else if (k === 'p') {
        take();
        exportAs('print');
      } else if (k === 'e' && shift) {
        take();
        exportPdf();
      } else if (k === 'f') {
        take();
        setFindOpen(true);
      }
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [closeTab, exportAs, exportPdf, getEditor, newFile, openFile, runSlot, saveFile]);

  /* Commands coming from the desktop shell. */
  useEffect(() => {
    if (!api.onCommand) return undefined;
    return api.onCommand((command) => {
      if (command === 'new') newFile();
      else if (command === 'open') openFile();
      else if (command === 'save') saveFile(false);
      else if (command === 'saveAs') saveFile(true);
      else if (command === 'exportPdf') exportPdf();
      else if (command === 'find') setFindOpen((v) => !v);
    });
  }, [exportPdf, newFile, openFile, saveFile]);

  /* Opening a document passed on the command line, or double-clicked. */
  useEffect(() => {
    let alive = true;
    (async () => {
      try {
        const res = await api.startup();
        if (!alive || !res || res.canceled) return;
        const bytes = new Uint8Array(res.bytes);
        const check = preflight(bytes);
        if (!check.ok) {
          rejectOpen(check.message);
          return;
        }
        addTabWithDocument({ bytes, path: res.path, name: res.name });
        setStatus(`${t('status.opened')} ${res.name || ''}`);
        watchOpenResult(res.name || '');
        setTimeout(refreshStats, 1200);
      } catch (err) {
        /* nothing */
      }
    })();
    return () => {
      alive = false;
    };
  }, [addTabWithDocument, refreshStats, rejectOpen, watchOpenResult]);

  /* Test hooks used by the harnesses and by the desktop shell's --selftest. */
  useEffect(() => {
    window.__qalamTest = {
      openPath: async (filePath) => {
        const res = await api.openPath(filePath);
        addTabWithDocument({ bytes: new Uint8Array(res.bytes), path: res.path, name: res.name });
        await new Promise((r) => setTimeout(r, 1500));
        return { ok: true, name: res.name };
      },
      replaceText: async (find, replace) => {
        const editor = getEditor();
        const matches = (editor && editor.findMatches(find)) || [];
        if (!matches.length) return { replaced: 0 };
        await editor.exec({ type: 'replaceMatch', match: matches[0], text: replace });
        await new Promise((r) => setTimeout(r, 200));
        return { replaced: 1, stats: countStats(editor) };
      },
      saveTo: async (filePath) => {
        const editor = getEditor();
        const buf = await editor.save();
        const res = await api.save({
          path: filePath,
          bytes: new Uint8Array(buf),
          suggestedName: 'test.docx',
        });
        markDirty(false);
        return res;
      },
      exportPdfTo: async (filePath) => {
        preparePrint(getEditor());
        await new Promise((r) => setTimeout(r, 400));
        const res = await api.exportPdf({ path: filePath, suggestedName: 'test.pdf' });
        cleanupPrint();
        return res;
      },
      selfTest: async () => {
        const results = [];
        const add = (name, ok, detail) => results.push({ name, ok: Boolean(ok), detail: String(detail ?? '') });
        const editor = getEditor();
        add('editor mounted', Boolean(editor), editor ? 'instance present' : 'no editor instance');
        if (editor) {
          try {
            const buf = await editor.save();
            add('save returns a docx', buf && buf.byteLength > 1000, `${buf ? buf.byteLength : 0} bytes`);
            const bytes = new Uint8Array(buf);
            add('saved bytes are a zip', bytes[0] === 0x50 && bytes[1] === 0x4b, `first bytes ${bytes[0]},${bytes[1]}`);
            const check = preflight(bytes);
            add('saved file passes the open check', check.ok, check.ok ? 'accepted' : check.message);
            const stats = countStats(editor);
            add('page count readable', stats.pages > 0, `${stats.pages} pages, ${stats.words} words`);
          } catch (err) {
            add('save returns a docx', false, String(err));
          }
        }
        const junk = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9]);
        const junkCheck = preflight(junk);
        add('garbage is rejected', !junkCheck.ok, junkCheck.message || 'accepted, which is wrong');
        const broken = preflight(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]));
        add('encrypted file is named as encrypted', !broken.ok && broken.message.includes('كلمة سر'), broken.message);
        const shadows = await readShadows();
        add('recovery store reachable', Array.isArray(shadows), `${shadows.length} shadow copies`);
        return JSON.stringify({ ok: results.every((r) => r.ok), results });
      },
      stats: () => countStats(getEditor()),
      tabCount: () => tabsRef.current.length,
      saveRepeatedly: async (times, name) => {
        const editor = getEditor();
        const active = () => tabsRef.current.find((item) => item.id === activeIdRef.current);
        const out = [];
        for (let i = 0; i < times; i += 1) {
          const tab = active();
          const revision = revisionRef.current;
          const buf = await editor.save();
          const bytes = bytesForDisk(tab, buf);
          const res = await fetch(`/save?name=${encodeURIComponent(name)}`, { method: 'POST', body: bytes });
          commitSave(tab.id, bytes, tab.path, tab.name, revision);
          out.push({ size: bytes.length, status: res.status });
        }
        return out;
      },
      paragraphShape: () => {
        const editor = getEditor();
        if (!editor || !editor.getParagraphs) return { error: 'no editor' };
        const list = editor.getParagraphs();
        const sample = list.slice(0, 6).map((par) => ({
          keys: Object.keys(par).slice(0, 25),
          text: String(par.acceptedText ?? par.text ?? '').slice(0, 24),
          styleId: par.styleId ?? par.style ?? null,
          blockId: par.blockId ?? null,
        }));
        return { count: list.length, sample };
      },
      setUiLanguage: (value) => setLang(value === 'en' ? 'en' : 'ar'),
      uiLanguage: () => lang,
      demoSpellPanel: () => {
        setSpellOn(true);
        setSpellReady(true);
        setSpellCount(4);
        setSpellWords([
          { word: 'Youssef', count: 2 },
          { word: 'Adel', count: 1 },
          { word: 'C#', count: 1 },
        ]);
        setUserWords({ ar: ['يوسف'], en: ['Warqly'] });
        setUserWordsPath('C:/Users/me/AppData/Local/Warqly/dict/userdict-en.txt');
      },
      listHtml: () => {
        const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
        const marker = pane && pane.querySelector('.docx-list-marker');
        if (!marker) return '';
        const par = marker.closest('.docx-paragraph-fragment') || marker.parentElement;
        const lines = par.querySelectorAll('.layout-line');
        const lineInfo = Array.from(lines).slice(0, 3).map((line) => ({
          cls: line.className,
          style: (line.getAttribute('style') || '').slice(0, 150),
          position: getComputedStyle(line).position,
        }));
        return { lineInfo, children: Array.from(par.children).slice(0, 6).map((c) => c.className) };
      },
      listGeometry: () => {
        const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
        if (!pane) return [];
        return Array.from(pane.querySelectorAll('.docx-list-marker')).slice(0, 8).map((el) => {
          const rect = el.getBoundingClientRect();
          const par = el.closest('.docx-paragraph') || el.parentElement;
          const run = par ? par.querySelector('.layout-run-text') : null;
          const runRect = run ? run.getBoundingClientRect() : null;
          const pRect = par ? par.getBoundingClientRect() : null;
          return {
            text: (el.textContent || '').slice(0, 12),
            style: el.getAttribute('style'),
            left: Math.round(rect.left),
            right: Math.round(rect.right),
            parLeft: pRect ? Math.round(pRect.left) : null,
            parRight: pRect ? Math.round(pRect.right) : null,
            dir: par ? getComputedStyle(par).direction : null,
            runLeft: runRect ? Math.round(runRect.left) : null,
            runRight: runRect ? Math.round(runRect.right) : null,
            parText: par ? (par.textContent || '').slice(0, 10) : '',
            /* Union of every run box on the line: where the ink actually is, so a marker's
               position can be read against the text it belongs to instead of a single run. */
            inkLeft: par
              ? Math.round(Math.min(...Array.from(par.querySelectorAll('.layout-run-text')).map((r) => r.getBoundingClientRect().left)))
              : null,
            inkRight: par
              ? Math.round(Math.max(...Array.from(par.querySelectorAll('.layout-run-text')).map((r) => r.getBoundingClientRect().right)))
              : null,
            runs: par ? par.querySelectorAll('.layout-run-text').length : 0,
            align: par ? getComputedStyle(par).textAlign : null,
          };
        });
      },
      dirtyFlags: () => tabsRef.current.map((t) => ({ name: t.name, dirty: t.dirty })),
      shadowCount: async () => (await readShadows()).length,
      forceShadow: async () => {
        for (const tab of tabsRef.current) {
          if (!tab.dirty) continue;
          const editor = editorsRef.current.get(tab.id);
          if (!editor) continue;
          const buf = await editor.save();
          await writeShadow(shadowKey(tab), {
            bytes: new Uint8Array(buf),
            name: tab.name,
            path: tab.path,
            savedAt: Date.now(),
          });
        }
        return true;
      },
      spellCheckText: async (text) => {
        const bad = await misspelled(text);
        return {
          words: String(text || '').split(/\s+/).filter(Boolean).length,
          bad: bad.map((entry) => (typeof entry === 'string' ? entry : entry.word)),
        };
      },
      spellState: () => ({
        on: spellOn,
        ready: spellReady,
        count: spellCount,
        words: spellWords.length,
        ignored: ignoredRef.current.size,
      }),
      runSlot: (slot) => runSlot(slot),
      countBold: async () => {
        const editor = getEditor();
        const buf = await editor.save();
        const text = new TextDecoder('utf-8', { fatal: false }).decode(new Uint8Array(buf));
        const inXml = (text.match(/<w:b[ />]/g) || []).length;
        const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
        let inDom = 0;
        if (pane) {
          pane.querySelectorAll('.layout-run-text, span').forEach((el) => {
            const weight = getComputedStyle(el).fontWeight;
            if (Number(weight) >= 600) inDom += 1;
          });
        }
        return { inXml, inDom };
      },
      shortcutCounts: () => window.__shortcutCounts || {},
      probeShortcuts: async () => {
        window.__shortcutCounts = {};
        const press = (key, code, extra) =>
          document.body.dispatchEvent(
            new KeyboardEvent('keydown', { key, code, keyCode: code, ctrlKey: true, bubbles: true, cancelable: true, ...(extra || {}) })
          );
        ['b', 'i', 'u', 'z', 'y', 'a', 'f', 's', 'n', 'w'].forEach((k) => press(k, k.toUpperCase().charCodeAt(0)));
        press('e', 69, { shiftKey: true });
        await new Promise((r) => setTimeout(r, 400));
        return { handled: window.__shortcutCounts };
      },
      probeBold: async () => {
        const editor = getEditor();
        const out = {};
        const page = document.querySelector('.qalam-tab-pane:not([hidden]) .docx-page');
        if (page) page.click();
        await new Promise((r) => setTimeout(r, 300));
        const found = editor.findMatches('Paragraph 1') || [];
        out.matches = found.length;
        if (found.length) {
          editor.selectMatch(found[0]);
          out.selected = 'yes';
        }
        await new Promise((r) => setTimeout(r, 200));
        out.boldBefore = await window.__qalamTest.countBold();
        out.directBold = window.__qalamTest.runSlot('text.bold');
        await new Promise((r) => setTimeout(r, 400));
        out.boldAfterDirect = await window.__qalamTest.countBold();
        window.__qalamTest.runSlot('history.undo');
        await new Promise((r) => setTimeout(r, 300));
        const fire = (key, code) =>
          document.body.dispatchEvent(
            new KeyboardEvent('keydown', { key, code, keyCode: code, ctrlKey: true, bubbles: true, cancelable: true })
          );
        fire('b', 66);
        await new Promise((r) => setTimeout(r, 400));
        out.boldAfterCtrlB = await window.__qalamTest.countBold();
        fire('b', 66);
        await new Promise((r) => setTimeout(r, 400));
        out.boldAfterSecondCtrlB = await window.__qalamTest.countBold();
        document.body.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'z', code: 90, keyCode: 90, ctrlKey: true, bubbles: true, cancelable: true })
        );
        await new Promise((r) => setTimeout(r, 400));
        out.boldAfterUndo = await window.__qalamTest.countBold();
        return out;
      },
      exportText: async () => {
        const editor = getEditor();
        const buf = await editor.save();
        const out = convertDocx(new Uint8Array(buf), 'export.html');
        return {
          markdown: out.markdown,
          html: out.html,
          htmlLength: out.html.length,
          media: (out.media || []).map((file) => ({ name: file.name, bytes: file.bytes.length })),
        };
      },
      addTabFromUrl: async (url, name) => {
        const res = await fetch(url);
        const bytes = new Uint8Array(await res.arrayBuffer());
        addTabWithDocument({ bytes, path: null, name: name || url });
        await new Promise((r) => setTimeout(r, 1500));
        return { ok: true, tabs: tabsRef.current.length };
      },
      switchTab: (index) => {
        const tab = tabsRef.current[index];
        if (!tab) return { ok: false };
        selectTab(tab.id);
        return { ok: true, active: tab.name };
      },
      textOfActive: () => {
        const editor = getEditor();
        try {
          return editor.getParagraphs().map((p) => p.acceptedText ?? p.text ?? '').join('|');
        } catch (err) {
          return '';
        }
      },
      state: () => ({
        tabs: tabsRef.current.map((t) => ({ name: t.name, path: t.path, dirty: t.dirty })),
        active: activeIdRef.current,
      }),
    };
  }, [addTabWithDocument, getEditor, markDirty, selectTab, exportAs, runSlot, spellOn, spellReady, spellCount]);

  /* Test hook: make an edit so autosave and recovery can be exercised. */
  useEffect(() => {
    if (!location.search.includes('autotest=edit')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const editor = getEditor();
        if (!editor) return;
        const found = editor.findMatches('Back to') || [];
        if (found.length) {
          await editor.exec({ type: 'replaceMatch', match: found[0], text: 'Edited and left unsaved' });
        }
        document.body.dataset.autotestEdit = 'done';
      } catch (err) {
        document.body.dataset.autotestEdit = String(err);
      }
    }, 2000);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: two documents, edited separately, each keeping its own content. */
  useEffect(() => {
    if (!location.search.includes('autotest=tabs')) return undefined;
    const timer = setTimeout(async () => {
      const out = [];
      try {
        const t = window.__qalamTest;
        out.push(['initial tabs', t.tabCount()]);
        await t.replaceText('This paragraph runs left to right', 'FIRST TAB EDIT');
        await t.addTabFromUrl('./fixtures/merged-cells.docx', 'merged.docx');
        out.push(['after add', t.tabCount()]);
        await t.replaceText('merged across three columns', 'SECOND TAB EDIT');
        const textTwo = t.textOfActive();
        t.switchTab(0);
        await new Promise((r) => setTimeout(r, 200));
        await new Promise((r) => setTimeout(r, 800));
        const textOne = t.textOfActive();
        out.push(['tab one keeps its edit', textOne.includes('FIRST TAB EDIT')]);
        out.push(['tab two keeps its edit', textTwo.includes('SECOND TAB EDIT')]);
        out.push(['tab one untouched by tab two', !textOne.includes('SECOND TAB EDIT')]);
        out.push(['state', t.state()]);
      } catch (err) {
        out.push(['error', String(err)]);
      }
      document.body.dataset.tabs = JSON.stringify(out);
    }, 2500);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: convert the open document to Markdown and HTML. */
  useEffect(() => {
    if (!location.search.includes('autotest=export')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const out = await window.__qalamTest.exportText();
        document.body.dataset.export = JSON.stringify(out);
      } catch (err) {
        document.body.dataset.export = JSON.stringify({ error: String(err) });
      }
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: does the editor already handle Word's own shortcuts? */
  useEffect(() => {
    if (!location.search.includes('autotest=shortcuts')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const out = await window.__qalamTest.probeShortcuts();
        document.body.dataset.shortcuts = JSON.stringify(out);
      } catch (err) {
        document.body.dataset.shortcuts = JSON.stringify({ error: String(err) });
      }
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: add a header, a footer and a page number, then save for inspection. */
  useEffect(() => {
    if (!location.search.includes('autotest=headers')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const t = window.__qalamTest;
        const results = {
          header: t.runSlot('insert.header'),
          footer: t.runSlot('insert.footer'),
          pageNumber: t.runSlot('insert.pageNumber'),
          comment: t.runSlot('review.addComment'),
        };
        await new Promise((r) => setTimeout(r, 800));
        const editor = getEditor();
        const buf = await editor.save();
        await fetch('/save?name=out-headers.docx', { method: 'POST', body: bytesForDisk(tabsRef.current.find((item) => item.id === activeIdRef.current), buf) });
        document.body.dataset.headers = JSON.stringify(results);
      } catch (err) {
        document.body.dataset.headers = JSON.stringify({ error: String(err) });
      }
    }, 3000);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: spell-check a fixed string, and report what the editor exposes. */
  useEffect(() => {
    if (!location.search.includes('autotest=spelldebug')) return undefined;
    const timer = setTimeout(async () => {
      const out = {};
      try {
        out.text = await window.__qalamTest.spellCheckText('This paragraf has a mistkae in it.');
        const editor = getEditor();
        out.hasGetParagraphs = typeof (editor && editor.getParagraphs);
        const paragraphs = (editor && editor.getParagraphs && editor.getParagraphs()) || [];
        out.paragraphs = paragraphs.length;
        out.firstText = paragraphs[0] ? (paragraphs[0].acceptedText || paragraphs[0].text || '').slice(0, 60) : null;
        out.hasSetHighlights = typeof (editor && editor.setHighlights);
      } catch (err) {
        out.error = String(err);
      }
      document.body.dataset.spelldebug = JSON.stringify(out);
    }, 4000);
    return () => clearTimeout(timer);
  }, [getEditor]);

  /* Test hook: turn spell checking on and report what it found. */
  useEffect(() => {
    if (!location.search.includes('autotest=spell')) return undefined;
    const timer = setTimeout(async () => {
      try {
        setSpellOn(true);
        await new Promise((r) => setTimeout(r, 6000));
        const state = window.__qalamTest.spellState();
        document.body.dataset.spell = JSON.stringify({ state });
      } catch (err) {
        document.body.dataset.spell = JSON.stringify({ error: String(err) });
      }
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  /* Regression run for the audit findings that live in the page. */
  useEffect(() => {
    if (!location.search.includes('autotest=regress')) return undefined;
    const timer = setTimeout(async () => {
      const out = {};
      try {
        const t = window.__qalamTest;
        out.afterLoad = t.dirtyFlags();
        await t.replaceText('This paragraph runs left to right', 'EDITED IN TAB ONE');
        await new Promise((r) => setTimeout(r, 400));
        out.afterEditOne = t.dirtyFlags();
        await t.addTabFromUrl('./fixtures/merged-cells.docx', 'second.docx');
        await new Promise((r) => setTimeout(r, 1800));
        await t.replaceText('merged across three columns', 'EDITED IN TAB TWO');
        await new Promise((r) => setTimeout(r, 400));
        out.afterEditTwo = t.dirtyFlags();
        await t.forceShadow();
        out.shadows = await t.shadowCount();
      } catch (err) {
        out.error = String(err);
      }
      document.body.dataset.regress = JSON.stringify(out);
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (!location.search.includes('autotest=doublesave')) return undefined;
    if (window.__doubleSaveRan) return undefined;
    window.__doubleSaveRan = true;
    let cancelled = false;
    (async () => {
      const ready = () => {
        const editor = getEditor();
        if (!editor || !editor.getParagraphs) return false;
        try {
          return editor.getParagraphs().some((p) => String(p.acceptedText ?? p.text ?? '').length > 0);
        } catch (err) {
          return false;
        }
      };
      for (let i = 0; i < 300 && !ready(); i += 1) await new Promise((r) => setTimeout(r, 50));
      const out = {};
      try {
        await window.__qalamTest.replaceText('left to right', 'SURVIVES THREE SAVES');
        await new Promise((r) => setTimeout(r, 900));
        out.saves = await window.__qalamTest.saveRepeatedly(3, 'multi.docx');
        // A save must leave the tab clean: the dot, the close prompt and the recovery copy
        // all hang off this flag.
        await new Promise((r) => setTimeout(r, 2000));
        out.dirtyAfterSave = tabsRef.current.map((tab) => tab.dirty);
        // The recovery writer only writes for a document with unsaved edits, so a clean tab
        // here is what keeps the next launch from offering a pointless copy back.
        out.shadows = await window.__qalamTest.shadowCount();
      } catch (err) {
        out.error = String(err);
      }
      if (!cancelled) document.body.dataset.doublesave = JSON.stringify(out);
    })();
    return () => {
      cancelled = true;
    };
  }, [getEditor]);

  useEffect(() => {
    if (!location.search.includes('autotest=merge')) return undefined;
    const timer = setTimeout(() => {
      document.body.dataset.merge = JSON.stringify({});
    }, 4000);
    return () => clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (!location.search.includes('autotest=earlyedit')) return undefined;
    let cancelled = false;
    (async () => {
      // Edit the moment the editor exists, before any settling timer would have run.
      for (let i = 0; i < 200 && !getEditor(); i += 1) {
        await new Promise((r) => setTimeout(r, 50));
      }
      const editor = getEditor();
      const out = {};
      if (!editor) {
        out.error = 'no editor';
      } else {
        try {
          await window.__qalamTest.replaceText('left to right', 'EDITED IMMEDIATELY');
        } catch (err) {
          out.editError = String(err);
        }
        await new Promise((r) => setTimeout(r, 700));
        out.dirty = tabsRef.current.map((tab) => tab.dirty);
      }
      if (!cancelled) document.body.dataset.earlyedit = JSON.stringify(out);
    })();
    return () => {
      cancelled = true;
    };
  }, [getEditor]);

  useEffect(() => {
    if (!location.search.includes('autotest=parshape')) return undefined;
    const timer = setTimeout(() => {
      document.body.dataset.parshape = JSON.stringify(window.__qalamTest.paragraphShape());
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (!location.search.includes('autotest=listgeo')) return undefined;
    const timer = setTimeout(() => {
      document.body.dataset.listgeo = JSON.stringify(window.__qalamTest.listGeometry());
      document.body.dataset.listhtml = window.__qalamTest.listHtml();
    }, 3000);
    return () => clearTimeout(timer);
  }, []);

  useEffect(() => {
    const match = location.search.match(/autotest=uilang-(ar|en)/);
    if (!match) return undefined;
    const timer = setTimeout(() => window.__qalamTest.setUiLanguage(match[1]), 2000);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: open the navigation pane, click its last heading, and publish what moved.
     `nojump=1` leaves the click out, for a before-and-after pair. */
  useEffect(() => {
    if (!location.search.includes('autotest=outline')) return undefined;
    const surface = () => {
      const pane = document.querySelector('.qalam-tab-pane:not([hidden])');
      if (!pane) return null;
      return (
        Array.from(pane.querySelectorAll('*')).find((el) => el.scrollHeight > el.clientHeight + 40) ||
        null
      );
    };
    const timer = setTimeout(() => {
      setOutlineOpen(true);
      setTimeout(() => {
        const items = Array.from(document.querySelectorAll('.qalam-outline li button'));
        const scroller = surface();
        const before = scroller ? Math.round(scroller.scrollTop) : null;
        const last = items[items.length - 1];
        if (last && !location.search.includes('nojump=1')) last.click();
        setTimeout(() => {
          const now = surface();
          document.body.dataset.outline = JSON.stringify({
            items: items.map((el) => el.textContent),
            inert: items.filter((el) => el.disabled).length,
            scrollTopBefore: before,
            scrollTopAfter: now ? Math.round(now.scrollTop) : null,
          });
        }, 1200);
      }, 2200);
    }, 2500);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: open the page-setup dialog, choose landscape, apply, and publish both readings. */
  useEffect(() => {
    if (!location.search.includes('autotest=setup')) return undefined;
    const timer = setTimeout(() => {
      openPageSetup();
      setTimeout(() => {
        const dialog = document.querySelector('.qalam-setup');
        const fields = dialog
          ? Array.from(dialog.querySelectorAll('select, input, button')).map((el) => el.value || el.textContent)
          : [];
        const editor = editorsRef.current.get(activeId);
        const before = editor && editor.getPageSetup ? editor.getPageSetup() : null;
        const landscape = dialog && dialog.querySelectorAll('.qalam-setup-choice button')[1];
        if (landscape) landscape.click();
        setTimeout(() => {
          const apply = document.querySelector('.qalam-setup-apply');
          if (apply) apply.click();
          setTimeout(() => {
            const current = editor && editor.getPageSetup ? editor.getPageSetup() : null;
            document.body.dataset.setup = JSON.stringify({ fields, before, after: current });
          }, 900);
        }, 400);
      }, 1200);
    }, 2500);
    return () => clearTimeout(timer);
  }, [openPageSetup, activeId]);

  /* Test hook: rename a heading, save, and report the pane's list before and after. */
  useEffect(() => {
    if (!location.search.includes('autotest=staleoutline')) return undefined;
    const list = () => Array.from(document.querySelectorAll('.qalam-outline li button')).map((el) => el.textContent);
    const timer = setTimeout(async () => {
      if (window.__staleRan) return;
      window.__staleRan = true;
      setOutlineOpen(true);
      setTimeout(async () => {
        const before = list();
        const editor = editorsRef.current.get(activeId);
        if (editor) {
          const headings = readOutline(outlineTab.savedBytes || outlineTab.bytes);
          const placed = withBlockIds(headings, editor.getParagraphs ? editor.getParagraphs() : []);
          const first = placed.find((item) => item.blockId);
          if (first) {
            /* Text inserts at the selection, not at a target: put the caret at the heading's
               first character and type there, as a person would. */
            const current = editor.getSelectionRange();
            const at = { blockId: first.blockId, offset: 0 };
            window.__renameResult = editor.exec({
              type: 'setSelection',
              range: { anchor: at, head: at, scope: current ? current.scope : undefined },
            });
            window.__renameResult = editor.exec({ type: 'insertText', text: 'Renamed ' });
          }
        }
        const renamed = editor && editor.getParagraphs
          ? editor.getParagraphs().slice(0, 3).map((item) => (item.acceptedText ?? item.text ?? '').slice(0, 24))
          : [];
        /* A person types and then saves: let the edit settle, so the tab is dirty before the
           save reads it, exactly as it would be in a real session. */
        await new Promise((resolve) => setTimeout(resolve, 800));
        const savedOk = await saveFile(false);
        setTimeout(() => {
          const tabNow = tabsRef.current.find((item) => item.id === activeIdRef.current) || {};
          let savedHasRename = null;
          try {
            const bytes = tabNow.savedBytes;
            savedHasRename = bytes
              ? new TextDecoder('utf-8', { fatal: false }).decode(bytes).includes('Renamed')
              : false;
          } catch (err) {
            savedHasRename = 'decode failed';
          }
          document.body.dataset.staleoutline = JSON.stringify({
            before,
            after: list(),
            renamed,
            savedOk,
            hasSavedBytes: Boolean(tabNow.savedBytes),
            savedBytesLength: tabNow.savedBytes ? tabNow.savedBytes.length : 0,
            savedHasRename,
            exec: window.__renameResult ? JSON.parse(JSON.stringify(window.__renameResult)) : null,
          });
        }, 1500);
      }, 2000);
    }, 2500);
    return () => clearTimeout(timer);
  }, [activeId, outlineTab, saveFile]);

  /* Test hook: change the top margin for THIS SECTION only and post the result for inspection. */
  useEffect(() => {
    if (!location.search.includes('autotest=scopesetup')) return undefined;
    const timer = setTimeout(() => {
      openPageSetup();
      setTimeout(async () => {
        const top = document.querySelectorAll('.qalam-setup-field input')[0];
        if (top) {
          const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
          setter.call(top, '3.00');
          top.dispatchEvent(new Event('input', { bubbles: true }));
        }
        setTimeout(async () => {
          const apply = document.querySelector('.qalam-setup-apply');
          if (apply) apply.click();
          setTimeout(async () => {
            const editor = editorsRef.current.get(activeId);
            const buf = editor && editor.save ? await editor.save() : null;
            if (buf) {
              await fetch('/save?name=two-sections-out.docx', { method: 'POST', body: buf });
            }
            document.body.dataset.scopesetup = JSON.stringify({ posted: Boolean(buf) });
          }, 900);
        }, 400);
      }, 1200);
    }, 2500);
    return () => clearTimeout(timer);
  }, [activeId, openPageSetup]);

  /* Test hooks for the table of contents.
     `autotest=toc` puts the caret at the top, inserts the TOC and posts the saved bytes.
     `autotest=tocrefresh` renames the first heading, runs the button again (which refreshes a
     document that already has a TOC) and posts the result, so the cached rows can be compared. */
  useEffect(() => {
    const mode = location.search.includes('autotest=tocrefresh')
      ? 'tocrefresh'
      : location.search.includes('autotest=toc')
        ? 'toc'
        : null;
    if (!mode) return undefined;
    document.body.dataset.tocstart = mode;
    const post = async (name) => {
      const editor = getEditor();
      const buf = editor && editor.save ? await editor.save() : null;
      if (buf) await fetch(`/save?name=${name}`, { method: 'POST', body: buf });
      return Boolean(buf);
    };
    const timer = setTimeout(async () => {
      /* The effect re-runs as state settles; the work happens once. */
      if (window.__tocRan) return;
      window.__tocRan = true;
      /* A document still opening has no editor yet: wait for it rather than give up. */
      let editor = getEditor();
      for (let i = 0; i < 60 && !editor; i += 1) {
        await new Promise((resolve) => setTimeout(resolve, 300));
        editor = getEditor();
      }
      if (!editor) {
        document.body.dataset.toc = JSON.stringify({ error: 'no editor after waiting' });
        return;
      }
      try {
      const scope = (editor.getSelectionRange() || {}).scope;
      if (mode === 'toc') {
        const first = (editor.getParagraphs ? editor.getParagraphs() : [])[0];
        let placed = null;
        if (first) {
          const at = { blockId: first.blockId, offset: 0 };
          placed = editor.exec({ type: 'setSelection', range: { anchor: at, head: at, scope } });
        }
        const inserted = editor.exec({ type: 'insertToc' });
        setTimeout(async () => {
          const posted = await post('toc-out.docx');
          document.body.dataset.toc = JSON.stringify({
            mode,
            posted,
            hasFirst: Boolean(first),
            hasScope: Boolean(scope),
            placed: placed ? { ok: placed.ok, code: placed.code || null, reason: placed.reason || null } : null,
            inserted: inserted ? { ok: inserted.ok, code: inserted.code || null, reason: inserted.reason || null } : null,
          });
        }, 1500);
        return;
      }
      /* The heading itself, not a TOC row that carries the same words and a page number. */
      const target = (editor.getParagraphs ? editor.getParagraphs() : []).find(
        (item) => (item.acceptedText ?? item.text ?? '') === 'Long document'
      );
      if (target) {
        const at = { blockId: target.blockId, offset: 0 };
        editor.exec({ type: 'setSelection', range: { anchor: at, head: at, scope } });
        editor.exec({ type: 'insertText', text: 'Renamed ' });
      }
      setTimeout(async () => {
        const again = editor.exec({ type: 'insertToc' });
        const refreshed = again && again.ok === false
          ? editor.exec({ type: 'refreshToc', mode: 'entire' })
          : null;
        setTimeout(async () => {
          const posted = await post('toc-refreshed.docx');
          document.body.dataset.toc = JSON.stringify({
            mode,
            posted,
            renamed: Boolean(target),
            again: again ? { ok: again.ok, code: again.code || null } : null,
            refreshed: refreshed ? { ok: refreshed.ok, changed: refreshed.changed, code: refreshed.code || null } : null,
          });
        }, 1500);
      }, 900);
      } catch (err) {
        document.body.dataset.toc = JSON.stringify({ error: String(err && err.message ? err.message : err) });
      }
    }, 3000);
    return () => {};
  }, [activeId, getEditor, insertTableOfContents, outlineTab]);

  useEffect(() => {
    if (!location.search.includes('autotest=spellpanel')) return undefined;
    const timer = setTimeout(() => window.__qalamTest.demoSpellPanel(), 2500);
    return () => clearTimeout(timer);
  }, []);

  /* Browser-side run of the same self test the desktop shell calls. */
  useEffect(() => {
    if (!location.search.includes('selftest=1')) return undefined;
    const timer = setTimeout(async () => {
      try {
        const result = await window.__qalamTest.selfTest();
        document.body.dataset.selftest = result;
      } catch (err) {
        document.body.dataset.selftest = JSON.stringify({ ok: false, results: [{ name: 'hook', ok: false, detail: String(err) }] });
      }
    }, 2500);
    return () => clearTimeout(timer);
  }, []);

  /* Test hook: save the active tab and post the bytes back. */
  useEffect(() => {
    const saveName = new URLSearchParams(location.search).get('save');
    if (!saveName) return undefined;
    let cancelled = false;
    (async () => {
      for (let i = 0; i < 150 && !getEditor(); i += 1) {
        await new Promise((r) => setTimeout(r, 200));
      }
      await new Promise((r) => setTimeout(r, 1500));
      const editor = getEditor();
      if (!editor) {
        document.body.dataset.saveResult = JSON.stringify({ error: 'no editor' });
        return;
      }
      try {
        const started = performance.now();
        const buf = await editor.save();
        const ms = Math.round(performance.now() - started);
        const active = tabsRef.current.find((item) => item.id === activeIdRef.current);
        const payload = bytesForDisk(active, buf);
        const res = await fetch(`/save?name=${encodeURIComponent(saveName)}`, {
          method: 'POST',
          body: payload,
        });
        if (!cancelled) {
          document.body.dataset.saveResult = JSON.stringify({ ms, bytes: buf.byteLength, status: res.status });
        }
      } catch (err) {
        if (!cancelled) document.body.dataset.saveResult = JSON.stringify({ error: String(err) });
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [getEditor]);

  const title = (activeTab?.name || `${t('status.newDoc')}.docx`).replace(/\.docx$/i, '');

  /* A blank document is named in the interface language, including after a switch. */
  useEffect(() => {
    setTabs((list) =>
      list.map((tab) => (tab.blank && !tab.path ? { ...tab, name: `${t('app.new')}.docx` } : tab))
    );
  }, [lang, t]);

  useEffect(() => {
    try {
      localStorage.setItem('warqly.language', lang);
    } catch (err) {
      /* the switch still works for this run */
    }
    document.documentElement.lang = lang;
  }, [lang]);

  useEffect(() => {
    document.title = 'Warqly';
    if (api.setTitle) api.setTitle(title);
  }, [title]);

  return (
    <div className={`qalam-app${reading ? ' qalam-reading' : ''}`} >
      {reading && (
        <button
          type="button"
          className="qalam-reading-exit"
          onClick={() => toggleReading(false)}
          title={t('reading.exit')}
        >
          {t('reading.exit')} ✕
        </button>
      )}
      <div className="qalam-tabbar" dir={dir}>
        {tabs.map((tab) => (
          <div
            key={tab.id}
            className={`qalam-tab${tab.id === activeId ? ' qalam-tab--active' : ''}`}
            onClick={() => selectTab(tab.id)}
            role="tab"
            aria-selected={tab.id === activeId}
          >
            <span className="qalam-tab-name">
              {tab.dirty ? '● ' : ''}
              {tab.name}
            </span>
            <button
              type="button"
              className="qalam-tab-close"
              title="إغلاق المستند"
              onClick={(e) => {
                e.stopPropagation();
                closeTab(tab.id);
              }}
            >
              ✕
            </button>
          </div>
        ))}
        <button type="button" className="qalam-tab-new" onClick={newFile} title={t('action.newTitle')}>
          +
        </button>
        <button
          type="button"
          className={`qalam-outline-toggle${outlineOpen ? ' qalam-outline-toggle--on' : ''}`}
          onClick={() => setOutlineOpen((open) => !open)}
          title={t('outline.title')}
          aria-pressed={outlineOpen}
        >
          {t('outline.button')}
        </button>
      </div>

      {spellOn && (
        <div className="qalam-spell" dir={dir}>
          <div className="qalam-spell-row">
            <span className="qalam-spell-title">
              {spellReady ? t('spell.count', { count: spellCount }) : t('spell.preparing')}
            </span>
            {spellWords.slice(0, 12).map((entry) => (
              <span key={entry.word} className="qalam-spell-chip">
                <span className="qalam-spell-word">{entry.word}</span>
                <button type="button" title={t('spell.ignoreTitle')} onClick={() => ignoreWord(entry.word)}>
                  {t('spell.ignore')}
                </button>
                <button type="button" title={t('spell.addTitle')} onClick={() => addWord(entry.word)}>
                  {t('spell.add')}
                </button>
              </span>
            ))}
            {!spellWords.length && spellReady ? <span className="qalam-spell-ok">{t('spell.none')}</span> : null}
          </div>
          <details className="qalam-spell-dict">
            <summary>
              {t('spell.mine', { count: userWords.ar.length + userWords.en.length })}
            </summary>
            <div className="qalam-spell-dict-body">
              {userWords.ar.length + userWords.en.length === 0 ? (
                <span className="qalam-spell-ok">{t('spell.mineEmpty')}</span>
              ) : (
                ['ar', 'en'].map((language) =>
                  userWords[language].map((word) => (
                    <span key={`${language}-${word}`} className="qalam-spell-chip">
                      <span className="qalam-spell-word">{word}</span>
                      <button type="button" title={t('spell.removeTitle')} onClick={() => removeUserWord(language, word)}>
                        ✕
                      </button>
                    </span>
                  ))
                )
              )}
              {userWordsPath ? <span className="qalam-spell-path">{userWordsPath}</span> : null}
            </div>
          </details>
        </div>
      )}

      {findOpen && (
        <FindBar
          getEditor={getEditor}
          tabs={tabs}
          activeId={activeId}
          onJump={jumpToMatch}
          onClose={() => setFindOpen(false)}
          t={t}
          dir={dir}
        />
      )}

      <div className="qalam-editor-host" ref={hostRef}>
        {outlineOpen && (
          <aside className="qalam-outline" dir={dir}>
            <div className="qalam-outline-head">
              <span>{t('outline.title')}</span>
              <button type="button" onClick={() => setOutlineOpen(false)} title={t('outline.close')}>
                ✕
              </button>
            </div>
            {outline.length === 0 ? (
              <div className="qalam-outline-empty">{t('outline.empty')}</div>
            ) : (
              <ul>
                {outline.map((heading, index) => (
                  <li
                    key={`${heading.text}-${index}`}
                    style={{ paddingInlineStart: `${(heading.level - 1) * 14}px` }}
                  >
                    <button
                      type="button"
                      disabled={!heading.blockId}
                      onClick={() => goToHeading(heading)}
                      title={heading.text}
                    >
                      {heading.text}
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </aside>
        )}
        {tabs.map((tab) => (
          <div
            key={tab.id}
            className="qalam-tab-pane"
            hidden={tab.id !== activeId}
          >
            <DocxEditor
              document={tab.bytes}
              fonts={fonts}
              mode="edit"
              i18n={lang === 'ar' ? ar : en}
              title={(tab.name || `${t('status.newDoc')}.docx`).replace(/\.docx$/i, '')}
              onTitleChange={() => {}}
              onSave={() => saveFile(false)}
              onOpen={openFile}
              menu={false}
              rulers
              onReady={(editor) => {
                editorsRef.current.set(tab.id, editor);
                applyZoom(editor, zoomRef.current);
                document.body.dataset.readyMs = String(Math.round(performance.now()));
                // The editor reports a change while it mounts. Until an edit really changes
                // the document, a change is checked against what was loaded, not trusted.
                armedRef.current.set(tab.id, false);
                const takeBaseline = () => {
                  try {
                    const paragraphs = editor.getParagraphs ? editor.getParagraphs() : [];
                    baselineRef.current.set(
                      tab.id,
                      paragraphs.map((p) => p.acceptedText ?? p.text ?? '').join('\n')
                    );
                  } catch (err) {
                    baselineRef.current.delete(tab.id);
                  }
                };
                takeBaseline();
                setTimeout(takeBaseline, 400);
                setTimeout(refreshStats, 600);
              }}
              onChange={() => {
                if (!armedRef.current.get(tab.id)) {
                  checkFirstEdit(tab.id);
                  return;
                }
                revisionRef.current += 1;
                if (!tabsRef.current.find((t) => t.id === tab.id)?.dirty) markDirty(true, tab.id);
                if (tab.id === activeIdRef.current) scheduleStats();
              }}
              renderTitleBarLeft={() => (
                <div className="qalam-actions" dir={dir}>
                  <button type="button" onClick={newFile} title={t('action.newTitle')}>
                    {t('app.new')}
                  </button>
                  <button type="button" onClick={openFile} title={t('action.openTitle')}>
                    {t('app.open')}
                  </button>
                  <button type="button" onClick={() => saveFile(false)} title={t('action.saveTitle')}>
                    {t('app.save')}
                  </button>
                  <button type="button" onClick={() => saveFile(true)} title={t('action.saveAsTitle')}>
                    {t('app.saveAs')}
                  </button>
                  <button type="button" onClick={exportPdf} title={t('action.pdfTitle')}>
                    PDF
                  </button>
                  <button type="button" onClick={() => exportAs('md')} title={t('action.mdTitle')}>
                    MD
                  </button>
                  <button type="button" onClick={() => exportAs('html')} title={t('action.htmlTitle')}>
                    HTML
                  </button>
                  <button type="button" onClick={() => exportAs('print')} title={t('action.printTitle')}>
                    {t('app.print')}
                  </button>
                  <button type="button" onClick={() => setFindOpen((v) => !v)} title={t('action.findTitle')}>
                    {t('app.find')}
                  </button>
                  <button type="button" onClick={openPageSetup} title={t('action.setupTitle')}>
                    {t('app.setup')}
                  </button>
                  <button type="button" onClick={insertTableOfContents} title={t('action.tocTitle')}>
                    {t('app.toc')}
                  </button>
                  <span className="qalam-insert">
                    <button
                      type="button"
                      onClick={() => setInsertOpen((v) => !v)}
                      title={t('action.insertTitle')}
                      aria-expanded={insertOpen}
                    >
                      {t('app.insert')}
                    </button>
                    {insertOpen && (
                      <span className="qalam-insert-menu" role="menu">
                        <button type="button" onClick={() => insertAtCaret('pageBreak')}>
                          {t('insert.pageBreak')}
                        </button>
                        <button type="button" onClick={() => insertAtCaret('date')}>
                          {t('insert.date')}
                        </button>
                        <button type="button" onClick={() => insertAtCaret('rule')}>
                          {t('insert.rule')}
                        </button>
                      </span>
                    )}
                  </span>
                  <button
                    type="button"
                    onClick={() => toggleReading(true)}
                    title={t('action.readingTitle')}
                  >
                    {t('app.reading')}
                  </button>
                  <button type="button" onClick={() => setTemplatesOpen(true)} title={t('action.templatesTitle')}>
                    {t('app.templates')}
                  </button>
                  <button
                    type="button"
                    onClick={() => setSpellOn((v) => !v)}
                    title={t('action.spellTitle')}
                    data-active={spellOn || undefined}
                  >
                    {spellOn ? t('app.spellOn') : t('app.spell')}
                  </button>
                  <button type="button" onClick={() => runSlot('insert.header')} title={t('action.headerTitle')}>
                    {t('app.header')}
                  </button>
                  <button type="button" onClick={() => runSlot('insert.footer')} title={t('action.footerTitle')}>
                    {t('app.footer')}
                  </button>
                  <button type="button" onClick={() => runSlot('insert.pageNumber')} title={t('action.pageNumberTitle')}>
                    {t('app.pageNumber')}
                  </button>
                  <button
                    type="button"
                    onClick={() => setLang((v) => (v === 'ar' ? 'en' : 'ar'))}
                    title={t('action.languageTitle')}
                    data-lang-switch=""
                  >
                    {t('app.language')}
                  </button>
                </div>
              )}
            />
          </div>
        ))}
      </div>

      {notice && (
        <div className={`qalam-notice qalam-notice--${notice.kind}`} dir={dir} role="status">
          <span>{notice.text}</span>
          <button type="button" onClick={() => setNotice(null)} aria-label="إغلاق">
            ✕
          </button>
        </div>
      )}

      {setupOpen && (
        <PageSetup
          t={t}
          dir={dir}
          setup={setupState}
          onApply={applyPageSetup}
          onClose={() => setSetupOpen(false)}
        />
      )}

      {templatesOpen && (
        <div className="qalam-modal-backdrop">
          <div className="qalam-modal qalam-templates" dir="rtl">
            <h3>{t('templates.title')}</h3>
            <p className="qalam-templates-hint">{t('templates.hint')}</p>
            <div className="qalam-template-grid">
              {[
                ['cv-ar.docx', 'سيرة ذاتية (عربي)'],
                ['cv-en.docx', 'CV (English)'],
                ['letter-ar.docx', 'خطاب رسمي (عربي)'],
                ['letter-en.docx', 'Formal letter (English)'],
                ['report-ar.docx', 'تقرير مدرسي (عربي)'],
                ['report-en.docx', 'School report (English)'],
                ['paper-ar.docx', 'ورقة بحثية (عربي)'],
                ['paper-en.docx', 'Research paper (English)'],
              ].map(([file, label]) => (
                <button key={file} type="button" className="qalam-template" onClick={() => openTemplate(file, label)}>
                  {label}
                </button>
              ))}
            </div>
            <div className="qalam-modal-actions">
              <button type="button" onClick={() => setTemplatesOpen(false)}>
                إغلاق
              </button>
            </div>
          </div>
        </div>
      )}

      {recovery && (
        <div className="qalam-modal-backdrop">
          <div className="qalam-modal" dir="rtl">
            <p>
              {recovery.length === 1
                ? `فيه نسخة من «${recovery[0].name || t('status.newDoc')}» اتعدّلت وانت مش محفوظها، من ${new Date(
                    recovery[0].savedAt
                  ).toLocaleString('ar-EG')}. تفتحها؟`
                : `فيه ${recovery.length} مستندات اتعدّلوا وانت مش محفوظهم، آخرهم «${
                    recovery[0].name || t('status.newDoc')
                  }» من ${new Date(recovery[0].savedAt).toLocaleString('ar-EG')}. تفتحهم كلهم؟`}
            </p>
            <div className="qalam-modal-actions">
              <button type="button" className="qalam-primary" onClick={restoreShadow}>
                {recovery.length === 1 ? t('recovery.open') : t('recovery.openAll')}
              </button>
              <button type="button" onClick={discardShadow}>
                {t('recovery.delete')}
              </button>
            </div>
          </div>
        </div>
      )}

      {ask && (
        <div className="qalam-modal-backdrop">
          <div className="qalam-modal" dir="rtl">
            <p>{ask.message}</p>
            <div className="qalam-modal-actions">
              <button
                type="button"
                className="qalam-primary"
                onClick={() => {
                  ask.resolve(true);
                  setAsk(null);
                }}
              >
                {t('confirm.continue')}
              </button>
              <button
                type="button"
                onClick={() => {
                  ask.resolve(false);
                  setAsk(null);
                }}
              >
                {t('confirm.cancel')}
              </button>
            </div>
          </div>
        </div>
      )}

      <div className="qalam-status" dir="rtl">
        <label className="qalam-zoom" title={t('action.zoomTitle')}>
          <span>{t('app.zoom')}</span>
          <select
            value={zoomChoice.mode === 'fit' ? 'fit' : String(zoomChoice.level)}
            onChange={(e) => {
              const value = e.target.value;
              if (value === 'fit') chooseZoom({ mode: 'fit' });
              else chooseZoom({ mode: 'fixed', level: Number(value) });
            }}
          >
            <option value="fit">{t('zoom.fit')}</option>
            {[0.5, 0.75, 1, 1.25, 1.5, 2].map((level) => (
              <option key={level} value={String(level)}>
                {Math.round(level * 100)}%
              </option>
            ))}
          </select>
        </label>
        <span className="qalam-status-file">
          {activeTab?.dirty ? '● ' : ''}
          {activeTab?.name}
          {activeTab?.path ? '' : ` ${t('status.unsaved')}`}
        </span>
        <span className="qalam-status-mid">{busy ? t('status.working') : status}</span>
        <span className="qalam-status-stats">
          {spellOn ? `${t('spell.count', { count: spellCount })} · ` : ''}
          {stats.words} كلمة · {stats.chars} حرف · {stats.pages || 1} صفحة
          {buildStamp ? ` · ${buildStamp}` : ''}
        </span>
      </div>
    </div>
  );
}
