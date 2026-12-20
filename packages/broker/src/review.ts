import type { BrokerOptions, Right } from './grants.ts';
import type { Messages } from './messages.ts';
import { escape } from './screen.ts';

export function list(rights: readonly Right[]) {
  return '<ul class="permissions">' + rights.map(r => row(r)).join('') + '</ul>';
}

function row({ label, description }: Right, coverage = '') {
  return `<li><strong>${escape(label)}</strong><span>${escape(description)}</span>${coverage}</li>`;
}

type Section = 'remove' | 'add' | 'selected' | 'keep';
const categories = ['actions', 'programs', 'individual', 'reads'] as const;
type Item = {
  service: string;
  icon?: string;
  category: typeof categories[number];
  html: string;
  changed: boolean;
};

// Use the same selected read identities as the program contract. A retained
// program can still gain or lose reads. Never fold those changes into a summary.
function coverage(right: Right, section: Section, selected: readonly Right[], prior: readonly Right[], text: Messages) {
  if (right.mode !== 'program' || !(right.requiresAny || right.requiresEligible)) return { html: '', changed: false };
  const ids = new Set(right.requiresEligible ? [right.requiresEligible] : right.requiresAny?.flat());
  const matches = (read: Right) => read.effect === 'read' && !read.mode && ids.has(read.id);
  const before = prior.filter(matches);
  const after = selected.filter(matches);
  const lost = section === 'keep' ? before.filter(r => !after.some(a => a.id === r.id)) : [];
  const gained = (read: Right) => section === 'keep' && !before.some(r => r.id === read.id);
  const changed = lost.length > 0 || after.some(gained);
  const reads = (items: Right[], title: string) => `<div class="coverage"><b>${title}</b><ul>` +
    items.map(r => `<li>${escape(r.label)}${gained(r) ? ` <em>${text.gained}</em>` : ''}</li>`).join('') + '</ul></div>';
  const removed = section === 'remove';
  const current = removed ? before : after;
  const html = (lost.length ? reads(lost, text.lostReads) : '') + (current.length
    ? reads(current, removed ? text.priorReads : text.availableReads)
    : `<div class="coverage">${text.noReads}</div>`);
  return { html, changed };
}

// Accept only decorative path geometry from the app's static 24px icon.
function icon(svg?: string) {
  const path = svg && /<path d="([MmZzLlHhVvCcSsQqTtAaEe0-9.,+ -]+)"\/>/.exec(svg)?.[1];
  return path ? `<svg aria-hidden="true" width="22" height="22" viewBox="0 0 24 24" fill="currentColor"><path d="${path}"/></svg>` : '';
}

function services(items: Item[], text: Messages, collapsed: boolean) {
  const groups = Map.groupBy(items, item => item.service);
  return Array.from(groups, ([service, group]) => {
    const heading = `<span class="service-name">${icon(group[0]?.icon)}${escape(service)} (${group.length})</span>`;
    const summary: string[] = [];
    const body = categories.map(category => {
      const rows = group.filter(item => item.category === category);
      if (!rows.length) return '';
      const title = `${text[category]} (${rows.length})`;
      summary.push(title);
      return `<h4>${title}</h4><ul class="permissions">${rows.map(item => item.html).join('')}</ul>`;
    }).join('');
    if (!collapsed) return `<div class="service-group"><h3>${heading}</h3>${body}</div>`;
    return `<details class="service-group"><summary>${heading}<span class="breakdown">${summary.join(' · ')}</span></summary>${body}</details>`;
  }).join('');
}

export function reviewSections(options: BrokerOptions, language: string | null, text: Messages,
  selected: Right[], prior: Right[], retained: Set<string>, replacing: boolean) {
  const { groupChoice } = options;
  function section(key: Section, rights: Right[]) {
    if (!rights.length) return '';
    if (!groupChoice) return `<h2>${text[key]}</h2>` + list(rights);
    const items = rights.map((right): Item => {
      const { service, separate, icon } = groupChoice(right, language);
      const category = right.effect !== 'read' ? 'actions' : right.mode === 'program' ? 'programs' : separate ? 'individual' : 'reads';
      const reads = coverage(right, key, selected, prior, text);
      return { service, icon, category, html: row(right, reads.html), changed: reads.changed };
    });
    items.sort((a, b) => categories.indexOf(a.category) - categories.indexOf(b.category));
    // Only a complete disconnection has one uniform consequence. Keep
    // every partial removal, new grant and change in program coverage open.
    const revokeAll = key === 'remove' && replacing && !selected.length;
    const visible = items.filter(item => key !== 'keep' || item.changed);
    const unchanged = items.filter(item => key === 'keep' && !item.changed);
    return `<section class="review-section" data-review="${key}"><h2>${text[key]} (${items.length})</h2>` +
      (key === 'keep' && visible.length ? `<p>${text.changedReads}</p>` : '') + services(visible, text, revokeAll) +
      (unchanged.length ? `<p>${text.unchanged}</p>` + services(unchanged, text, true) : '') + '</section>';
  }
  const removed = prior.filter(right => !retained.has(right.id));
  const added = selected.filter(right => !retained.has(right.id));
  const kept = selected.filter(right => retained.has(right.id));
  const overlap = removed.some(old => added.some(next => next.id === old.id));
  const html = (overlap ? `<aside class="warning">${text.overlap}</aside>` : '') +
    section('remove', removed) + section(replacing ? 'add' : 'selected', added) + section('keep', kept);
  return { html, removing: removed.length > 0, keeping: kept.length > 0 };
}
