import React, { useEffect, useMemo, useRef, useState } from 'react';

const STORAGE_KEY = 'makhzon_vite_v1';

const SEED = {
  dark: false,
  items: [
    { id: '1', name: 'كابل كهرباء 2×1', qty: 25, min: 10, unit: 'متر', cat: 'كابلات' },
    { id: '2', name: 'لمبة ليد 12 وات', qty: 4, min: 8, unit: 'قطعة', cat: 'إضاءة' },
    { id: '3', name: 'مفتاح مفرد', qty: 0, min: 5, unit: 'قطعة', cat: 'مفاتيح' }
  ],
  logs: [],
  snaps: []
};

function loadInitialState() {
  try {
    const raw = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
    return {
      dark: Boolean(raw.dark),
      items: Array.isArray(raw.items) ? raw.items : SEED.items,
      logs: Array.isArray(raw.logs) ? raw.logs : [],
      snaps: Array.isArray(raw.snaps) ? raw.snaps : []
    };
  } catch {
    return structuredClone(SEED);
  }
}

function exportStyledXLS(items, title = 'جرد المخزن') {
  const esc = (s) => String(s ?? '').replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const rows = items
    .map(
      (i, idx) =>
        `<tr style="background:${Number(i.qty) <= Number(i.min) ? '#fef2f2' : idx % 2 ? '#f9fafb' : '#fff'}"><td>${idx + 1}</td><td>${esc(i.name)}</td><td>${esc(i.unit)}</td><td><b>${i.qty}</b></td><td>${i.min}</td></tr>`
    )
    .join('');
  const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="UTF-8"></head><body dir="rtl"><table border="1" cellspacing="0" cellpadding="6"><tr><td colspan="5" style="background:#0f766e;color:#fff;font-weight:bold;text-align:center">${esc(title)}</td></tr><tr><th>#</th><th>الصنف</th><th>الوحدة</th><th>الرصيد</th><th>الحد</th></tr>${rows}</table></body></html>`;
  const url = URL.createObjectURL(new Blob(['\ufeff' + html], { type: 'application/vnd.ms-excel' }));
  const a = document.createElement('a');
  a.href = url;
  a.download = `gard-${new Date().toISOString().slice(0, 10)}.xls`;
  a.click();
  URL.revokeObjectURL(url);
}

function ItemSheet({ item, onClose, onSave, onDelete }) {
  const [name, setName] = useState(item?.name || '');
  const [qty, setQty] = useState(item?.qty ?? 0);
  const [min, setMin] = useState(item?.min ?? 5);
  const [unit, setUnit] = useState(item?.unit || 'قطعة');
  const [cat, setCat] = useState(item?.cat || '');

  const submit = (e) => {
    e.preventDefault();
    if (!name.trim()) return;
    onSave({
      id: item?.id || String(Date.now()),
      name: name.trim(),
      qty: Math.max(0, Number(qty || 0)),
      min: Math.max(0, Number(min || 0)),
      unit,
      cat: cat.trim()
    });
  };

  return (
    <div className="backdrop" onClick={onClose}>
      <form className="sheet" onClick={(e) => e.stopPropagation()} onSubmit={submit}>
        <div className="sheet-top">
          <h3>{item ? 'تعديل صنف' : 'صنف جديد'}</h3>
          <button className="btn-ghost" type="button" onClick={onClose}>إغلاق</button>
        </div>
        <div className="field">
          <label>الاسم</label>
          <input required value={name} onChange={(e) => setName(e.target.value)} placeholder="مثال: كابل كهرباء 2×1" />
        </div>
        <div className="grid-2">
          <div className="field">
            <label>الرصيد</label>
            <input type="number" min="0" value={qty} onChange={(e) => setQty(e.target.value)} />
          </div>
          <div className="field">
            <label>الحد الأدنى</label>
            <input type="number" min="0" value={min} onChange={(e) => setMin(e.target.value)} />
          </div>
        </div>
        <div className="grid-2">
          <div className="field">
            <label>الوحدة</label>
            <select value={unit} onChange={(e) => setUnit(e.target.value)}>
              {['قطعة', 'علبة', 'كرتونة', 'متر', 'لفة', 'كيلو'].map((u) => (
                <option key={u}>{u}</option>
              ))}
            </select>
          </div>
          <div className="field">
            <label>التصنيف</label>
            <input value={cat} onChange={(e) => setCat(e.target.value)} placeholder="كهرباء" />
          </div>
        </div>
        <div className="sheet-actions">
          <button className="btn-primary" type="submit">حفظ</button>
          {item && (
            <button className="danger" type="button" onClick={() => onDelete(item.id)}>
              حذف
            </button>
          )}
        </div>
      </form>
    </div>
  );
}

export default function App() {
  const [state, setState] = useState(loadInitialState);
  const [tab, setTab] = useState('inventory');
  const [filter, setFilter] = useState('all');
  const [query, setQuery] = useState('');
  const [toast, setToast] = useState('');
  const [lastMove, setLastMove] = useState(null);

  const [editingItem, setEditingItem] = useState(undefined);
  const [statementId, setStatementId] = useState(null);
  const [backupOpen, setBackupOpen] = useState(false);

  const [messages, setMessages] = useState([{ who: 'bot', text: 'جاهز. اكتب أو انطق أمر الخصم أو الإضافة.' }]);
  const [aiInput, setAiInput] = useState('');
  const chatRef = useRef(null);
  const toastTimer = useRef(null);

  useEffect(() => {
    document.body.classList.toggle('dark', state.dark);
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch {}
  }, [state]);

  useEffect(() => {
    if (chatRef.current) chatRef.current.scrollTop = chatRef.current.scrollHeight;
  }, [messages, tab]);

  const notify = (msg) => {
    setToast(msg);
    clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(() => setToast(''), 1800);
  };

  const metrics = useMemo(
    () => ({
      count: state.items.length,
      units: state.items.reduce((sum, i) => sum + Number(i.qty || 0), 0),
      alerts: state.items.filter((i) => Number(i.qty) <= Number(i.min)).length
    }),
    [state.items]
  );

  const filteredItems = useMemo(() => {
    const q = query.trim().toLowerCase();
    return state.items.filter((i) => {
      const matches = !q || i.name.toLowerCase().includes(q) || (i.cat || '').toLowerCase().includes(q);
      if (!matches) return false;
      if (filter === 'out') return Number(i.qty) === 0;
      if (filter === 'low') return Number(i.qty) > 0 && Number(i.qty) <= Number(i.min);
      if (filter === 'ok') return Number(i.qty) > Number(i.min);
      return true;
    });
  }, [state.items, query, filter]);

  const adjustQty = (id, delta, src = 'يدوي') => {
    const item = state.items.find((x) => x.id === id);
    if (!item) return;
    const before = Number(item.qty);
    const after = Math.max(0, before + delta);
    const diff = after - before;
    if (!diff) {
      notify('الرصيد صفر');
      return before;
    }

    const time = new Date().toLocaleTimeString('ar-EG', { hour: '2-digit', minute: '2-digit' });
    setLastMove({ id, before, name: item.name });
    setState((prev) => ({
      ...prev,
      items: prev.items.map((x) => (x.id === id ? { ...x, qty: after } : x)),
      logs: [{ id, name: item.name, diff, before, after, unit: item.unit, src, time }, ...prev.logs]
    }));
    notify(`${diff > 0 ? '+' : ''}${diff} ${item.name}`);
    return after;
  };

  const undoLastMove = () => {
    if (!lastMove) return notify('لا يوجد تراجع');
    setState((prev) => ({
      ...prev,
      items: prev.items.map((x) => (x.id === lastMove.id ? { ...x, qty: lastMove.before } : x))
    }));
    notify(`تم التراجع عن ${lastMove.name}`);
    setLastMove(null);
  };

  const saveItem = (formData) => {
    setState((prev) => {
      const exists = prev.items.some((x) => x.id === formData.id);
      return {
        ...prev,
        items: exists ? prev.items.map((x) => (x.id === formData.id ? formData : x)) : [formData, ...prev.items]
      };
    });
    setEditingItem(undefined);
    notify('تم الحفظ');
  };

  const deleteItem = (id) => {
    setState((prev) => ({ ...prev, items: prev.items.filter((x) => x.id !== id) }));
    setEditingItem(undefined);
    notify('تم الحذف');
  };

  const takeSnapshot = () => {
    const snap = {
      date: new Date().toLocaleString('ar-EG'),
      units: metrics.units,
      items: structuredClone(state.items)
    };
    setState((prev) => ({ ...prev, snaps: [snap, ...prev.snaps] }));
    notify('تم تقفيل اليوم');
  };

  const handleAI = (rawText) => {
    const text = (rawText ?? aiInput).trim();
    if (!text) return;
    setAiInput('');
    const reply = (botText) => setMessages((prev) => [...prev, { who: 'me', text }, { who: 'bot', text: botText }]);

    if (/نواقص/.test(text)) {
      const low = state.items.filter((i) => Number(i.qty) <= Number(i.min));
      return reply(low.length ? low.map((i) => `${i.name}: ${i.qty} ${i.unit}`).join('\n') : 'لا توجد نواقص');
    }
    if (/تقرير/.test(text)) {
      return reply(`الأصناف: ${metrics.count}\nالوحدات: ${metrics.units}`);
    }
    const n = Number(text.match(/\d+/)?.[0] || 1);
    const hit = state.items.find(
      (i) => text.includes(i.name) || i.name.split(' ').some((w) => w.length > 2 && text.includes(w))
    );
    if (hit && /نقص|اسحب|خصم|طلع/.test(text)) {
      const after = adjustQty(hit.id, -n, 'AI');
      return reply(`تم خصم ${n} من ${hit.name}. الرصيد: ${after}`);
    }
    if (hit && /زود|ضيف|ادخل|وارد/.test(text)) {
      const after = adjustQty(hit.id, n, 'AI');
      return reply(`تمت إضافة ${n} إلى ${hit.name}. الرصيد: ${after}`);
    }
    reply('اكتب مثلاً: "نقص 3 من كابل 2×1" أو "زود 5 على لمبة".');
  };

  const startVoice = () => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) return notify('غير مدعوم');
    const rec = new SR();
    rec.lang = 'ar-EG';
    rec.onresult = (e) => handleAI(e.results[0][0].transcript);
    rec.start();
  };

  const copyWhatsApp = () => {
    const text =
      `جرد ${new Date().toLocaleDateString('ar-EG')}\n` +
      state.items.map((i) => `- ${i.name}: ${i.qty} ${i.unit}`).join('\n');
    navigator.clipboard?.writeText(text).then(() => notify('تم النسخ'));
  };

  const statementItem = state.items.find((i) => i.id === statementId);

  return (
    <>
      <header className="topbar">
        <div className="wrap topbar-row">
          <div className="title-group">
            <h1>مخزون</h1>
            <span>{new Date().toLocaleDateString('ar-EG', { weekday: 'long', day: 'numeric', month: 'short' })}</span>
          </div>
          <div className="actions">
            <button className="btn-ghost" type="button" onClick={() => exportStyledXLS(state.items)}>
              تصدير
            </button>
            <button className="btn-ghost btn-icon" type="button" onClick={() => setBackupOpen(true)}>
              JSON
            </button>
            <button className="btn-ghost btn-icon" type="button" onClick={() => setState((p) => ({ ...p, dark: !p.dark }))}>
              ◐
            </button>
          </div>
        </div>
      </header>

      <main className="wrap">
        <section className="metrics">
          <div className="metric">
            <div className="k">الأصناف</div>
            <div className="v">{metrics.count}</div>
          </div>
          <div className="metric">
            <div className="k">إجمالي الوحدات</div>
            <div className="v">{metrics.units}</div>
          </div>
          <div className="metric alert">
            <div className="k">نواقص / نفد</div>
            <div className="v">{metrics.alerts}</div>
          </div>
        </section>

        {tab === 'inventory' && (
          <section>
            <div className="toolbar">
              <input
                className="search"
                type="search"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="بحث بالاسم أو التصنيف"
              />
              <button className="btn-primary" type="button" onClick={() => setEditingItem(null)}>
                + صنف
              </button>
            </div>
            <div className="filters">
              {[
                ['all', 'الكل'],
                ['low', 'نواقص'],
                ['out', 'نفد'],
                ['ok', 'متوفر']
              ].map(([key, label]) => (
                <button
                  key={key}
                  className={`pill ${filter === key ? 'active' : ''}`}
                  type="button"
                  onClick={() => setFilter(key)}
                >
                  {label}
                </button>
              ))}
            </div>
            <div className="list">
              {filteredItems.length ? (
                filteredItems.map((item) => {
                  const qty = Number(item.qty);
                  const min = Number(item.min);
                  const [tagText, tagClass] =
                    qty === 0 ? ['نفد', 't-bad'] : qty <= min ? ['نواقص', 't-warn'] : ['متوفر', 't-ok'];
                  return (
                    <div className="row" key={item.id}>
                      <div className="row-main" onClick={() => setStatementId(item.id)}>
                        <div className="row-title">{item.name}</div>
                        <div className="row-sub">
                          <span className={`tag ${tagClass}`}>{tagText}</span>
                          {item.cat && <span>{item.cat}</span>}
                          <span>حد {item.min}</span>
                        </div>
                      </div>
                      <div className="stepper">
                        <button className="step" type="button" onClick={() => adjustQty(item.id, -1)}>
                          −
                        </button>
                        <div className="qty">
                          <strong>{item.qty}</strong>
                          <small>{item.unit}</small>
                        </div>
                        <button className="step" type="button" onClick={() => adjustQty(item.id, 1)}>
                          +
                        </button>
                        <button className="btn-ghost btn-icon" type="button" onClick={() => setEditingItem(item)}>
                          ···
                        </button>
                      </div>
                    </div>
                  );
                })
              ) : (
                <div className="row" style={{ justifyContent: 'center', color: 'var(--ink-3)' }}>
                  لا توجد أصناف
                </div>
              )}
            </div>
          </section>
        )}

        {tab === 'ai' && (
          <section>
            <div className="filters">
              <button className="pill" type="button" onClick={() => handleAI('إيه النواقص؟')}>
                النواقص
              </button>
              <button className="pill" type="button" onClick={() => handleAI('تقرير المخزن')}>
                تقرير سريع
              </button>
              <button className="pill" type="button" onClick={undoLastMove}>
                تراجع
              </button>
            </div>
            <div className="chat" ref={chatRef}>
              {messages.map((m, idx) => (
                <div key={idx} className={`bubble ${m.who}`}>
                  {m.text}
                </div>
              ))}
            </div>
            <form
              className="composer"
              onSubmit={(e) => {
                e.preventDefault();
                handleAI();
              }}
            >
              <button className="btn-ghost btn-icon" type="button" style={{ height: 40, width: 40 }} onClick={startVoice}>
                🎤
              </button>
              <input value={aiInput} onChange={(e) => setAiInput(e.target.value)} placeholder="مثال: نقص 3 من كابل 2×1" />
              <button className="btn-primary" type="submit">
                تنفيذ
              </button>
            </form>
          </section>
        )}

        {tab === 'reports' && (
          <section>
            <div className="panel panel-row" style={{ marginBottom: 10 }}>
              <div>
                <div style={{ fontWeight: 700 }}>تقفيل جرد اليوم</div>
                <div style={{ fontSize: 12, color: 'var(--ink-3)' }}>حفظ لقطة للمقارنة وتصديرها</div>
              </div>
              <div className="actions">
                <button className="btn-ghost" type="button" onClick={copyWhatsApp}>
                  واتساب
                </button>
                <button className="btn-primary" type="button" onClick={takeSnapshot}>
                  تقفيل
                </button>
              </div>
            </div>

            {state.snaps.length ? (
              state.snaps.map((s, idx) => (
                <div className="panel panel-row" key={idx} style={{ marginBottom: 10 }}>
                  <span>
                    {s.date} · {s.units} وحدة
                  </span>
                  <button className="btn-ghost" type="button" onClick={() => exportStyledXLS(s.items, 'تقفيل ' + s.date)}>
                    Excel
                  </button>
                </div>
              ))
            ) : (
              <div className="panel" style={{ color: 'var(--ink-3)', marginBottom: 10 }}>
                لا توجد تقفيلات بعد
              </div>
            )}

            <div className="panel">
              <div className="panel-row" style={{ marginBottom: 8 }}>
                <strong>آخر الحركات</strong>
                <button className="btn-ghost" type="button" onClick={() => setState((p) => ({ ...p, logs: [] }))}>
                  مسح
                </button>
              </div>
              {state.logs.length ? (
                state.logs.slice(0, 40).map((l, i) => (
                  <div className="row" key={i}>
                    <span>
                      {l.name} <small style={{ color: 'var(--ink-3)' }}>{l.src} · {l.time}</small>
                    </span>
                    <strong style={{ color: l.diff >= 0 ? 'var(--ok)' : 'var(--bad)' }}>
                      {l.diff > 0 ? '+' : ''}
                      {l.diff}
                    </strong>
                  </div>
                ))
              ) : (
                <div style={{ color: 'var(--ink-3)' }}>السجل فارغ</div>
              )}
            </div>
          </section>
        )}
      </main>

      <nav className="nav">
        <div className="nav-inner">
          <button className={tab === 'inventory' ? 'active' : ''} type="button" onClick={() => setTab('inventory')}>
            المخزن
          </button>
          <button className={tab === 'ai' ? 'active' : ''} type="button" onClick={() => setTab('ai')}>
            المساعد
          </button>
          <button className={tab === 'reports' ? 'active' : ''} type="button" onClick={() => setTab('reports')}>
            التقارير
          </button>
        </div>
      </nav>

      {editingItem !== undefined && (
        <ItemSheet item={editingItem} onClose={() => setEditingItem(undefined)} onSave={saveItem} onDelete={deleteItem} />
      )}

      {statementItem && (
        <div className="backdrop" onClick={() => setStatementId(null)}>
          <div className="sheet" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-top">
              <h3>{statementItem.name}</h3>
              <button className="btn-ghost" type="button" onClick={() => setStatementId(null)}>
                إغلاق
              </button>
            </div>
            <div style={{ marginBottom: 10, color: 'var(--ink-2)' }}>
              الرصيد الحالي: <strong>{statementItem.qty} {statementItem.unit}</strong>
            </div>
            {state.logs.filter((l) => l.id === statementItem.id).length ? (
              state.logs
                .filter((l) => l.id === statementItem.id)
                .map((r, idx) => (
                  <div className="row" key={idx}>
                    <span>{r.src} · {r.time}</span>
                    <strong style={{ color: r.diff >= 0 ? 'var(--ok)' : 'var(--bad)' }}>
                      {r.diff > 0 ? '+' : ''}
                      {r.diff} → {r.after}
                    </strong>
                  </div>
                ))
            ) : (
              <div style={{ color: 'var(--ink-3)' }}>لا توجد حركات</div>
            )}
          </div>
        </div>
      )}

      {backupOpen && (
        <div className="backdrop" onClick={() => setBackupOpen(false)}>
          <div className="sheet" onClick={(e) => e.stopPropagation()}>
            <div className="sheet-top">
              <h3>نسخ احتياطي</h3>
              <button className="btn-ghost" type="button" onClick={() => setBackupOpen(false)}>
                إغلاق
              </button>
            </div>
            <div className="field">
              <button
                className="btn-primary"
                type="button"
                style={{ width: '100%' }}
                onClick={() => {
                  const url = URL.createObjectURL(new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' }));
                  const a = document.createElement('a');
                  a.href = url;
                  a.download = 'backup.json';
                  a.click();
                  URL.revokeObjectURL(url);
                }}
              >
                تحميل JSON
              </button>
            </div>
            <div className="field">
              <label htmlFor="restoreInput">استعادة ملف</label>
              <input
                id="restoreInput"
                type="file"
                accept=".json"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  const reader = new FileReader();
                  reader.onload = () => {
                    try {
                      const parsed = JSON.parse(reader.result);
                      setState({ ...SEED, ...parsed });
                      setBackupOpen(false);
                      notify('تمت الاستعادة');
                    } catch {
                      notify('ملف غير صالح');
                    }
                  };
                  reader.readAsText(file);
                }}
              />
            </div>
          </div>
        </div>
      )}

      {toast && <div className="toast">{toast}</div>}
    </>
  );
}
