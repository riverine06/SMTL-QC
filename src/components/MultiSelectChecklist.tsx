import { useMemo, useState } from 'react';

interface MultiSelectChecklistProps {
  label: string;
  options: string[];
  selected: string[];
  onChange: (next: string[]) => void;
  maxVisible?: number;
  allOptionLabel?: string;
  blankOptionLabel?: string;
}

export function MultiSelectChecklist({
  label,
  options,
  selected,
  onChange,
  maxVisible = 140,
  allOptionLabel,
  blankOptionLabel,
}: MultiSelectChecklistProps) {
  const [query, setQuery] = useState('');

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list = q ? options.filter((o) => o.toLowerCase().includes(q)) : options;
    return list.slice(0, maxVisible);
  }, [options, query, maxVisible]);

  const toggle = (item: string) => {
    if (selected.includes(item)) {
      onChange(selected.filter((x) => x !== item));
    } else {
      onChange([...selected, item]);
    }
  };

  const isAllChecked =
    Boolean(allOptionLabel) &&
    (selected.length === 0 || (options.length > 0 && selected.length === options.length));

  const showBlankOption =
    Boolean(blankOptionLabel) &&
    (!query.trim() || blankOptionLabel!.toLowerCase().includes(query.trim().toLowerCase()));

  return (
    <div className="space-y-1.5">
      <div className="flex items-center justify-between">
        <span className="text-xs font-medium text-slate-700">{label}</span>
        {selected.length > 0 && (
          <button
            type="button"
            onClick={() => onChange([])}
            className="text-xs text-blue-600 hover:text-blue-700"
          >
            Clear ({selected.length})
          </button>
        )}
      </div>

      {options.length > 6 && (
        <input
          type="text"
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          placeholder={`Search ${label.toLowerCase()}...`}
          className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded focus:outline-none focus:border-blue-500"
        />
      )}

      {options.length === 0 && !blankOptionLabel && !allOptionLabel ? (
        <p className="text-xs text-slate-400 italic py-1">No values in current dataset</p>
      ) : (
        <div className="max-h-36 overflow-y-auto border border-slate-200 rounded bg-slate-50/60 divide-y divide-slate-100">
          {allOptionLabel && (
            <label className="flex items-center gap-2 px-2.5 py-1.5 text-xs font-medium text-slate-800 bg-white hover:bg-slate-50 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={isAllChecked}
                onChange={() => {
                  if (selected.length > 0) {
                    onChange([]);
                  }
                }}
                className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
              />
              <span className="truncate">{allOptionLabel}</span>
            </label>
          )}
          {showBlankOption && blankOptionLabel && (
            <label className="flex items-center gap-2 px-2.5 py-1.5 text-xs text-slate-700 hover:bg-white cursor-pointer select-none">
              <input
                type="checkbox"
                checked={selected.includes(blankOptionLabel)}
                onChange={() => toggle(blankOptionLabel)}
                className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
              />
              <span className="truncate italic text-slate-600">{blankOptionLabel}</span>
            </label>
          )}
          {filtered.map((opt) => {
            const checked = selected.includes(opt);
            return (
              <label
                key={opt}
                className="flex items-center gap-2 px-2.5 py-1.5 text-xs text-slate-700 hover:bg-white cursor-pointer select-none"
              >
                <input
                  type="checkbox"
                  checked={checked}
                  onChange={() => toggle(opt)}
                  className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="truncate" title={opt}>
                  {opt}
                </span>
              </label>
            );
          })}
          {options.length > maxVisible && !query && (
            <div className="px-2.5 py-1 text-[11px] text-slate-400">
              Showing first {maxVisible} items. Type to search all {options.length}.
            </div>
          )}
        </div>
      )}
    </div>
  );
}
