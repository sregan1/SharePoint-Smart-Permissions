import * as React from 'react';
import { Button, Dropdown, Input, Option, tokens } from '@fluentui/react-components';
import { Delete16Regular } from '@fluentui/react-icons';
import * as strings from 'SmartPermissionsWebPartStrings';

// A named combination of the Report's filters, kept in this browser (per signed-in user).
export interface SavedFilterView {
  name: string;
  filterText: string;
  uniqueOnly: boolean;
  externalOnly: boolean;
  excludeLimited: boolean;
  excludeSharing: boolean;
  risk: string[];
  resultsView: 'objects' | 'principals';
}

const MAX_VIEWS = 20;

function readViews(key: string): SavedFilterView[] {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(key) ?? '[]');
    return Array.isArray(parsed) ? parsed.filter((v) => v && typeof v.name === 'string') : [];
  } catch {
    return [];
  }
}

function writeViews(key: string, views: SavedFilterView[]): void {
  try {
    window.localStorage.setItem(key, JSON.stringify(views));
  } catch { /* storage unavailable — the views just won't persist */ }
}

export interface SavedViewsProps {
  storageKey: string;
  /** The filters as they are right now, saved under a name when the user asks. */
  current: Omit<SavedFilterView, 'name'>;
  onApply: (view: SavedFilterView) => void;
}

export const SavedViews: React.FC<SavedViewsProps> = ({ storageKey, current, onApply }) => {
  const [views, setViews] = React.useState<SavedFilterView[]>(() => readViews(storageKey));
  const [selected, setSelected] = React.useState('');
  const [naming, setNaming] = React.useState(false);
  const [name, setName] = React.useState('');

  const save = (): void => {
    const trimmed = name.trim();
    if (!trimmed) return;
    // Saving under an existing name replaces that view.
    const others = views.filter((v) => v.name.toLowerCase() !== trimmed.toLowerCase());
    const next = [...others, { ...current, name: trimmed }].slice(-MAX_VIEWS);
    setViews(next);
    writeViews(storageKey, next);
    setSelected(trimmed);
    setNaming(false);
    setName('');
  };

  const remove = (): void => {
    const next = views.filter((v) => v.name !== selected);
    setViews(next);
    writeViews(storageKey, next);
    setSelected('');
  };

  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: tokens.spacingHorizontalS, flexWrap: 'wrap' }}>
      {views.length > 0 && (
        <Dropdown
          aria-label={strings.SavedViewsLabel}
          placeholder={strings.SavedViewsLabel}
          value={selected}
          selectedOptions={selected ? [selected] : []}
          onOptionSelect={(_, d) => {
            const view = views.find((v) => v.name === d.optionValue);
            if (view) {
              setSelected(view.name);
              onApply(view);
            }
          }}
          style={{ minWidth: '180px' }}
        >
          {views.map((v) => (
            <Option key={v.name} value={v.name} text={v.name}>{v.name}</Option>
          ))}
        </Dropdown>
      )}
      {selected && (
        <Button
          appearance="subtle"
          size="small"
          icon={<Delete16Regular />}
          title={strings.DeleteViewLabel}
          aria-label={strings.DeleteViewLabel}
          onClick={remove}
        />
      )}
      {naming ? (
        <>
          <Input
            value={name}
            onChange={(_, d) => setName(d.value)}
            onKeyDown={(e) => { if (e.key === 'Enter') save(); if (e.key === 'Escape') setNaming(false); }}
            placeholder={strings.ViewNamePlaceholder}
            aria-label={strings.ViewNamePlaceholder}
            maxLength={60}
            autoFocus
          />
          <Button size="small" appearance="primary" disabled={!name.trim()} onClick={save}>
            {strings.SaveViewButton}
          </Button>
          <Button size="small" appearance="subtle" onClick={() => { setNaming(false); setName(''); }}>
            {strings.CancelButton}
          </Button>
        </>
      ) : (
        <Button size="small" appearance="outline" onClick={() => setNaming(true)}>
          {strings.SaveViewButton}
        </Button>
      )}
    </div>
  );
};
