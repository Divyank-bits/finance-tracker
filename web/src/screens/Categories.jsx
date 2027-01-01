import { useState } from 'react';
import { TYPES } from '../data/constants.js';
import { useTheme } from '../themes/index.js';

function CategoryForm({ category, onSave, onCancel }) {
  const [form, setForm] = useState({
    name: category?.name || '', icon: category?.icon || '', keywords: (category?.keywords || []).join(', '), active: category?.active ?? true,
  });
  const bind = (key) => ({ value: form[key], onChange: (e) => setForm({ ...form, [key]: e.target.value }) });
  return (
    <form style={{ display: 'grid', gap: 10, marginTop: 10 }} onSubmit={(e) => {
      e.preventDefault();
      const keywords = [...new Set(form.keywords.split(',').map((k) => k.trim().toLowerCase()).filter(Boolean))];
      onSave({ id: category?.id, name: form.name, icon: form.icon.trim() || '💸', keywords, active: form.active });
    }}>
      <div style={{ display: 'grid', gridTemplateColumns: '76px 1fr', gap: 10 }}>
        <label className="label">Icon<input className="field" {...bind('icon')} maxLength={8} placeholder="💸" /></label>
        <label className="label">Name<input className="field" {...bind('name')} /></label>
      </div>
      <label className="label">Keywords, separated by commas<textarea className="field" {...bind('keywords')} rows={3} placeholder="swiggy, zomato" autoCapitalize="off" style={{ fontFamily: 'inherit', height: 'auto', paddingTop: 10, paddingBottom: 10, resize: 'vertical' }} /></label>
      {category && (
        <label className="sub" style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
          <input type="checkbox" checked={form.active} onChange={(e) => setForm({ ...form, active: e.target.checked })} style={{ width: 20, height: 20 }} />
          Show when adding entries
        </label>
      )}
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
        <button type="submit" className="button">Save</button>
        <button type="button" className="button quiet" onClick={onCancel}>Cancel</button>
      </div>
    </form>
  );
}

export default function Categories({ app }) {
  const { data, go, say, store } = app;
  const { scenes } = useTheme();
  const [type, setType] = useState('Expense');
  const [editing, setEditing] = useState(null); // a category id, or 'new'
  const list = data.categories.filter((c) => c.type === type);
  const save = (input) => {
    if (!store.saveCategory({ ...input, type })) return say(input.name.trim() ? 'That name is already used' : 'Enter a name');
    setEditing(null);
    return say('Category saved');
  };

  return (
    <scenes.Screen page="categories" kind="stack narrow" title="Categories" onBack={() => go('settings')}>
        <p className="sub" style={{ margin: 0 }}>When you import a statement, a row goes to the category whose keyword appears in it. The longest keyword wins.</p>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
          {TYPES.filter((t) => t !== 'Transfer').map((t) => (
            <button key={t} type="button" className="pill" aria-pressed={type === t} onClick={() => { setType(t); setEditing(null); }}>{t}</button>
          ))}
        </div>
        {editing === 'new'
          ? <section className="card"><h2 className="h2">New {type} category</h2><CategoryForm onSave={save} onCancel={() => setEditing(null)} /></section>
          : <button type="button" className="button" onClick={() => setEditing('new')}>Add a category</button>}
        <section className="card category-list" style={{ paddingTop: 4, paddingBottom: 4 }}>
          {list.map((c) => (editing === c.id ? (
            <div key={c.id} style={{ padding: '6px 0 12px' }}><CategoryForm category={c} onSave={save} onCancel={() => setEditing(null)} /></div>
          ) : (
            <button key={c.id} type="button" className="link-row" style={{ opacity: c.active ? 1 : 0.55 }} onClick={() => setEditing(c.id)} aria-label={`Edit ${c.name}`}>
              <span style={{ minWidth: 0 }}>
                <span style={{ display: 'block', fontSize: 18, fontWeight: 700, lineHeight: 1.2 }}>{c.icon} {c.name}{c.active ? '' : ' (hidden)'}</span>
                <span className="sub" style={{ overflowWrap: 'anywhere' }}>{c.keywords.join(', ') || 'No keywords'}</span>
              </span>
            </button>
          )))}
        </section>
    </scenes.Screen>
  );
}
