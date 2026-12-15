'use strict';
const tabs = [...document.querySelectorAll('[data-mode]')];
const sheet = document.querySelector('.sheet');
const tree = document.getElementById('trace-tree');
const tracePanel = document.getElementById('trace-panel');
const legend = document.getElementById('map-legend');
let currentMode = 'trace';
let expanded = true;

function row(label, value, location, options = {}) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = `tree-row ${options.child ? 'tree-child' : ''}`;
  if (options.expandable) button.setAttribute('aria-expanded', String(expanded));
  const element = document.createElement('span');
  const symbol = document.createElement('span');
  symbol.className = 'tree-symbol';
  symbol.setAttribute('aria-hidden', 'true');
  symbol.textContent = options.expandable ? (expanded ? '−' : '+') : '·';
  element.append(symbol, label);
  const val = document.createElement('span');
  val.textContent = value;
  const address = document.createElement('span');
  address.textContent = location;
  button.append(element, val, address);
  button.addEventListener('click', () => {
    if (options.expandable) { expanded = !expanded; renderTree(); }
    else {
      document.querySelectorAll('.tree-row').forEach(el => el.classList.remove('is-selected'));
      button.classList.add('is-selected');
      highlight(options.cell);
      const cellValue = document.getElementById(options.cell).textContent;
      document.getElementById('trace-footer').textContent = `Выбрана ячейка Модель!${location} · значение ${cellValue}`;
    }
  });
  tree.append(button);
}

function highlight(id) {
  document.querySelectorAll('.highlight-cell').forEach(el => el.classList.remove('highlight-cell'));
  if (id) document.getElementById(id)?.classList.add('highlight-cell');
}

function renderTree() {
  tree.replaceChildren();
  highlight(null);
  if (currentMode === 'trace') {
    row('D5 − D6', '96 000,00', 'D7', { expandable: true });
    if (expanded) {
      row('Выручка', '320 000,00', 'D5', { child: true, cell: 'cell-d5' });
      row('−D6 · Расходы', '(224 000,00)', 'D6', { child: true, cell: 'cell-d6' });
    }
  } else {
    row('Операционная прибыль', '96 000,00', 'D7', { expandable: true });
    if (expanded) row('Рентабельность · =D7/D5', '30,00%', 'D8', { child: true, cell: 'cell-d8' });
  }
  document.getElementById('trace-footer').textContent = 'Выберите строку, чтобы подсветить ячейку';
}

function setMode(mode) {
  currentMode = mode;
  expanded = true;
  tabs.forEach(tab => { const selected = tab.dataset.mode === mode; tab.setAttribute('aria-selected', String(selected)); tab.tabIndex = selected ? 0 : -1; });
  document.getElementById('demo-panel').setAttribute('aria-labelledby', `tab-${mode}`);
  const isMap = mode === 'map';
  sheet.classList.toggle('map-active', isMap);
  document.getElementById('cell-d7').classList.toggle('source-cell', !isMap);
  tracePanel.hidden = isMap;
  legend.hidden = !isMap;
  highlight(null);
  document.getElementById('trace-title').textContent = mode === 'trace' ? 'Источники формулы' : 'Зависимые ячейки';
  document.getElementById('demo-caption').textContent = {
    trace: 'От результата к исходным данным — по одному уровню за раз.',
    dependents: 'Изменится прибыль — изменится и рентабельность. Связь видна сразу.',
    map: 'Формулы и исходные данные различимы без открытия каждой ячейки.'
  }[mode];
  if (!isMap) renderTree();
}

tabs.forEach((tab, index) => {
  tab.addEventListener('click', () => setMode(tab.dataset.mode));
  tab.addEventListener('keydown', event => {
    let target;
    if (event.key === 'ArrowRight') target = (index + 1) % tabs.length;
    if (event.key === 'ArrowLeft') target = (index + tabs.length - 1) % tabs.length;
    if (event.key === 'Home') target = 0;
    if (event.key === 'End') target = tabs.length - 1;
    if (target === undefined) return;
    event.preventDefault();
    setMode(tabs[target].dataset.mode);
    tabs[target].focus();
  });
});
renderTree();

const menu = document.querySelector('.menu-toggle');
const navigation = document.getElementById('navigation');
function closeMenu() { navigation.classList.remove('is-open'); menu.setAttribute('aria-expanded', 'false'); menu.setAttribute('aria-label', 'Открыть меню'); }
menu.addEventListener('click', () => {
  const open = !navigation.classList.contains('is-open');
  navigation.classList.toggle('is-open', open);
  menu.setAttribute('aria-expanded', String(open));
  menu.setAttribute('aria-label', open ? 'Закрыть меню' : 'Открыть меню');
});
navigation.querySelectorAll('a').forEach(link => link.addEventListener('click', closeMenu));
document.addEventListener('keydown', event => { if (event.key === 'Escape' && navigation.classList.contains('is-open')) { closeMenu(); menu.focus(); } });
