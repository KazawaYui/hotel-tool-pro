// Hangar panel: tabs Body (sortie form, ribbon, vapour trails), Paint
// (schemes, four colour slots with swatches and a free colour picker) and
// Armor (metal / matte / ceramic), then Reset / Cancel / Assemble.
// Every change is a draft shown on the turntable; only Assemble saves it.
import { t, onLangChange, getLang } from '../ui/i18n.js';
import { MODES, MODE_PARAMS } from '../flight/modes.js';
import { ARMOR } from '../mech/mechMaterials.js';
import { PAINT_PRESETS, SWATCHES, RIBBON_SWATCHES, defaultConfig, cloneConfig } from './config.js';

const TABS = ['body', 'paint', 'armor'];
const SLOTS = [
  ['primary', 'hangar.primary', SWATCHES],
  ['secondary', 'hangar.secondary', SWATCHES],
  ['accent', 'hangar.accent', SWATCHES],
  ['ribbon', 'hangar.ribbonColor', RIBBON_SWATCHES],
];
const LOCALE = { vi: 'vi-VN', en: 'en-US', zh: 'zh-CN' };

export class HangarPanel {
  constructor({ onPreview, onCancel, onAssemble } = {}) {
    this.onPreview = onPreview;
    this.onCancel = onCancel;
    this.onAssemble = onAssemble;
    this.tab = 'body';
    this.busy = false;
    this.el = document.createElement('div');
    this.el.id = 'hangar';
    this.el.hidden = true;
    document.body.appendChild(this.el);
    this.el.addEventListener('click', (e) => this._click(e));
    this.el.addEventListener('input', (e) => this._input(e));
    onLangChange(() => { if (!this.el.hidden) this.render(); });
  }

  get open() { return !this.el.hidden; }

  get panel() { return this.el.querySelector('.hg-panel'); }

  show(cfg) {
    this.draft = cloneConfig(cfg);
    this.busy = false;
    this.render();
    this.el.hidden = false;
  }

  hide() { this.el.hidden = true; }

  cancel() { if (!this.busy) this.onCancel?.(); }

  render() {
    const d = this.draft;
    const nf = new Intl.NumberFormat(LOCALE[getLang()] || 'en-US', { maximumFractionDigits: 0 });
    const toggle = (act, on, key) =>
      `<button type="button" class="st-toggle${on ? ' on' : ''}" data-act="${act}" role="switch" aria-checked="${on}"><span>${t(key)}</span><i></i></button>`;
    let body = '';
    if (this.tab === 'body') {
      body = `
        <div class="hg-sec"><div class="hg-label">${t('hangar.form')}</div>
          <div class="hg-cards">${MODES.map((m) => {
            const p = MODE_PARAMS[m];
            return `<button type="button" class="hg-card${d.form === m ? ' on' : ''}" data-act="form" data-v="${m}">
              <b>${t(`mode.${m}`)}</b>
              <span>${t('hangar.speed', { v: nf.format(p.vmax * 3.6), ab: nf.format(p.vab * 3.6) })}</span>
              <em>${t(`hangar.desc.${m}`)}</em></button>`;
          }).join('')}</div>
        </div>
        <div class="hg-sec st-toggles">${toggle('ribbon', d.ribbon, 'hangar.ribbon')}${toggle('vapour', d.vapour, 'hangar.vapour')}</div>`;
    } else if (this.tab === 'paint') {
      const presetOn = (p) => SLOTS.every(([k]) => p.colors[k] === d.paint[k]);
      body = `
        <div class="hg-sec"><div class="hg-label">${t('hangar.presets')}</div>
          <div class="hg-presets">${PAINT_PRESETS.map((p) => `
            <button type="button" class="hg-preset${presetOn(p) ? ' on' : ''}" data-act="preset" data-v="${p.id}">
              <span class="hg-dots">${['primary', 'secondary', 'accent', 'ribbon'].map((k) => `<i style="background:${p.colors[k]}"></i>`).join('')}</span>
              ${t(`preset.${p.id}`)}</button>`).join('')}</div>
        </div>
        ${SLOTS.map(([slot, key, list]) => `
          <div class="hg-sec"><div class="hg-label">${t(key)} <i class="hg-cur" style="background:${d.paint[slot]}"></i></div>
            <div class="hg-swatches">${list.map((c) => `<button type="button" class="hg-sw${d.paint[slot] === c ? ' on' : ''}" data-act="color" data-slot="${slot}" data-v="${c}" style="background:${c}" aria-label="${c}"></button>`).join('')}
              <label class="hg-sw hg-custom${list.includes(d.paint[slot]) ? '' : ' on'}" title="${t('hangar.custom')}"${list.includes(d.paint[slot]) ? '' : ` style="background:${d.paint[slot]}"`}><input type="color" data-slot="${slot}" value="${d.paint[slot]}" aria-label="${t('hangar.custom')}"><span>+</span></label>
            </div>
          </div>`).join('')}`;
    } else {
      body = `
        <div class="hg-sec"><div class="hg-cards">${Object.keys(ARMOR).map((a) => `
          <button type="button" class="hg-card hg-armor${d.armor === a ? ' on' : ''}" data-act="armor" data-v="${a}">
            <i class="hg-ball hg-ball-${a}" style="--c:${d.paint.primary}"></i>
            <b>${t(`armor.${a}`)}</b><em>${t(`armor.${a}.d`)}</em></button>`).join('')}</div>
        </div>`;
    }
    this.el.innerHTML = `
      <div class="hg-head"><div class="logo-mark">LW</div><div><div class="hg-sub">Longwind</div><b>${t('hangar.title')}</b></div></div>
      <div class="hg-hint">${t('hangar.hint')}</div>
      <div class="hg-panel" role="dialog" aria-label="${t('hangar.title')}">
        <div class="hg-tabs" role="tablist">${TABS.map((k) => `<button type="button" role="tab" aria-selected="${this.tab === k}" class="${this.tab === k ? 'on' : ''}" data-act="tab" data-v="${k}">${t(`hangar.tab.${k}`)}</button>`).join('')}</div>
        <div class="hg-body">${body}</div>
        <div class="hg-actions">
          <button type="button" data-act="reset"${this.busy ? ' disabled' : ''}>${t('hangar.reset')}</button>
          <button type="button" data-act="cancel"${this.busy ? ' disabled' : ''}>${t('hangar.cancel')}</button>
          <button type="button" class="primary" data-act="assemble"${this.busy ? ' disabled' : ''}>${t(this.busy ? 'hangar.assembling' : 'hangar.assemble')}</button>
        </div>
      </div>`;
  }

  _changed() {
    this.render();
    this.onPreview?.(this.draft);
  }

  _click(e) {
    const b = e.target.closest('[data-act]');
    if (!b || b.disabled || (this.busy && b.dataset.act !== 'tab')) return;
    const d = this.draft, v = b.dataset.v;
    switch (b.dataset.act) {
      case 'tab': {
        this.tab = v;
        const scroll = this.el.querySelector('.hg-body');
        this.render();
        if (scroll) this.el.querySelector('.hg-body').scrollTop = 0;
        return;
      }
      case 'form': d.form = v; break;
      case 'ribbon': d.ribbon = !d.ribbon; break;
      case 'vapour': d.vapour = !d.vapour; break;
      case 'preset': Object.assign(d.paint, PAINT_PRESETS.find((p) => p.id === v).colors); break;
      case 'color': d.paint[b.dataset.slot] = v; break;
      case 'armor': d.armor = v; break;
      case 'reset': this.draft = defaultConfig(); break;
      case 'cancel': this.onCancel?.(); return;
      case 'assemble':
        this.busy = true;
        this.render();
        this.onAssemble?.(cloneConfig(this.draft));
        return;
      default: return;
    }
    // keep the scroll position of the tab while it re-renders
    const body = this.el.querySelector('.hg-body');
    const top = body?.scrollTop ?? 0;
    this._changed();
    const nb = this.el.querySelector('.hg-body');
    if (nb) nb.scrollTop = top;
  }

  // free colour picker: preview live, re-render only the marks
  _input(e) {
    const inp = e.target;
    if (!(inp instanceof HTMLInputElement) || inp.type !== 'color' || this.busy) return;
    this.draft.paint[inp.dataset.slot] = inp.value.toLowerCase();
    const sec = inp.closest('.hg-sec');
    sec.querySelector('.hg-cur').style.background = inp.value;
    sec.querySelectorAll('.hg-sw').forEach((s) => s.classList.toggle('on', s === inp.parentElement));
    inp.parentElement.style.background = inp.value;
    this.onPreview?.(this.draft);
  }
}
