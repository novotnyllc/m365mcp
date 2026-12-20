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

function destination(tag: 'h2' | 'h3' | 'p', id: string, heading: string, text: Messages) {
  return `<div class="service-head"><${tag} id="review-${id}" tabindex="-1">${heading}</${tag}>` +
    `<a href="#review-services">${text.back}</a></div>`;
}

type IndexGroup = { key: Section; action: string; links: string[] };

function services(items: Item[], text: Messages, collapsed: boolean, index?: IndexGroup) {
  const groups = Map.groupBy(items, item => item.service);
  return Array.from(groups, ([service, group], n) => {
    const name = `${escape(service)} (${group.length})`;
    const heading = `<span class="service-name">${icon(group[0]?.icon)}${name}</span>`;
    const summary: string[] = [];
    const body = categories.map(category => {
      const rows = group.filter(item => item.category === category);
      if (!rows.length) return '';
      const title = `${text[category]} (${rows.length})`;
      summary.push(title);
      return `<h4>${title}</h4><ul class="permissions">${rows.map(item => item.html).join('')}</ul>`;
    }).join('');
    if (index) {
      // The same service can appear in both removals and additions.
      const id = `${index.key}-${n}`;
      const label = index.action ? ` aria-label="${name} · ${index.action}"` : '';
      index.links.push(`<a href="#review-${id}"${label}>${heading}</a>`);
      const context = index.action ? `<small>${index.action}</small>` : '';
      return '<div class="service-group">' + destination('h3', id, heading + context, text) + body + '</div>';
    }
    if (!collapsed) return `<div class="service-group"><h3>${heading}</h3>${body}</div>`;
    return `<details class="service-group"><summary>${heading}<span class="breakdown">${summary.join(' · ')}</span></summary>${body}</details>`;
  }).join('');
}

export function reviewSections(options: BrokerOptions, language: string | null, text: Messages,
  selected: Right[], prior: Right[], retained: Set<string>, replacing: boolean) {
  const { groupChoice } = options;
  const removed = prior.filter(right => !retained.has(right.id));
  const added = selected.filter(right => !retained.has(right.id));
  const kept = selected.filter(right => retained.has(right.id));
  const overlap = removed.some(old => added.some(next => next.id === old.id));
  const sections: [Section, Right[]][] = [['remove', removed], [replacing ? 'add' : 'selected', added], ['keep', kept]];
  const groups = sections.filter(([, rights]) => rights.length).map(([key, rights]) => {
    if (!groupChoice) return { key, rights, visible: [], unchanged: [] };
    const items = rights.map((right): Item => {
      const { service, separate, icon } = groupChoice(right, language);
      const category = right.effect !== 'read' ? 'actions' : right.mode === 'program' ? 'programs' : separate ? 'individual' : 'reads';
      const reads = coverage(right, key, selected, prior, text);
      return { service, icon, category, html: row(right, reads.html), changed: reads.changed };
    });
    items.sort((a, b) => categories.indexOf(a.category) - categories.indexOf(b.category));
    const visible = items.filter(item => key !== 'keep' || item.changed);
    const unchanged = items.filter(item => key === 'keep' && !item.changed);
    return { key, rights, visible, unchanged };
  });
  // Only count expanded rows. A renewal or complete revocation already has
  // a compact service list. Keep partial removals and coverage changes open.
  const navigate = selected.length > 0 && groups.reduce((n, g) => n + g.visible.length, 0) > 30;
  const index: string[] = [];
  const body = groups.map(({ key, rights, visible, unchanged }) => {
    if (!groupChoice) return `<h2>${text[key]}</h2>` + list(rights);
    const action = key === 'selected' ? '' : key === 'keep' ? text.changedReads : text[key];
    const links: string[] = [];
    const rows = services(visible, text, !selected.length, navigate ? { key, action, links } : undefined);
    if (links.length) {
      const title = action ? `<h3>${action} (${visible.length})</h3>` : '';
      index.push(title + `<div class="service-links">${links.join('')}</div>`);
    }
    if (unchanged.length && navigate) index.push(`<a href="#review-unchanged">${text.unchanged} (${unchanged.length})</a>`);
    const label = navigate ? destination('p', 'unchanged', text.unchanged, text) : `<p>${text.unchanged}</p>`;
    return `<section class="review-section" data-review="${key}"><h2>${text[key]} (${rights.length})</h2>` +
      (key === 'keep' && visible.length ? `<p>${text.changedReads}</p>` : '') + rows +
      (unchanged.length ? label + services(unchanged, text, true) : '') + '</section>';
  }).join('');
  const navigation = navigate ? `<nav class="review-index" aria-labelledby="review-services"><h2 id="review-services" tabindex="-1">${text.jump}</h2>` +
    index.join('') + `<a href="#review-permissions">${text.permissions}</a></nav>` : '';
  const html = (overlap ? `<aside class="warning">${text.overlap}</aside>` : '') + navigation + body;
  const permissionsHeading = navigate ? destination('h2', 'permissions', text.permissions, text) : `<h2>${text.permissions}</h2>`;
  return { html, permissionsHeading, removing: removed.length > 0, keeping: kept.length > 0 };
}
