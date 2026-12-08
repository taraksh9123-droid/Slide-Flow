export class PresentationStore {
  constructor() {
    this.version = 1;
    this.presentation = this.loadRecovery() || this.createPresentation();
    this.history = [];
    this.future = [];
    this.saveTimer = null;
  }

  createPresentation() {
    const now = new Date().toISOString();
    return {
      version: 1,
      name: 'Presentation1',
      width: 1280,
      height: 720,
      theme: { name: 'Office', accent: '#4472c4', background: '#ffffff', font: 'Aptos' },
      slides: [{
        id: crypto.randomUUID(),
        name: 'Title Slide',
        hidden: false,
        section: '',
        background: { type: 'solid', color: '#ffffff' },
        transition: { type: 'none', duration: 0.5, advanceOnClick: true, advanceAfter: 0 },
        notes: '',
        objects: [
          { id: crypto.randomUUID(), type: 'text', x: 150, y: 220, w: 980, h: 110, text: 'Add a title', fontSize: 44, fontFamily: 'Aptos', color: '#1f1f1f', bold: true, align: 'center', rotation: 0, animation: null },
          { id: crypto.randomUUID(), type: 'text', x: 250, y: 350, w: 780, h: 70, text: 'Add a subtitle', fontSize: 24, fontFamily: 'Aptos', color: '#666666', align: 'center', rotation: 0, animation: null }
        ]
      }],
      masters: [],
      createdAt: now,
      updatedAt: now
    };
  }

  snapshot() {
    return JSON.stringify(this.presentation);
  }

  commit() {
    const state = this.snapshot();
    if (this.history.at(-1) !== state) {
      this.history.push(state);
      if (this.history.length > 100) this.history.shift();
    }
    this.future = [];
    this.presentation.updatedAt = new Date().toISOString();
    this.scheduleAutosave();
  }

  undo() {
    if (!this.history.length) return false;
    this.future.push(this.snapshot());
    this.presentation = JSON.parse(this.history.pop());
    this.scheduleAutosave();
    return true;
  }

  redo() {
    if (!this.future.length) return false;
    this.history.push(this.snapshot());
    this.presentation = JSON.parse(this.future.pop());
    this.scheduleAutosave();
    return true;
  }

  scheduleAutosave() {
    clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => this.autosave(), 700);
  }

  autosave() {
    localStorage.setItem('powrflow-autosave', this.snapshot());
  }

  loadRecovery() {
    try {
      const raw = localStorage.getItem('powrflow-autosave');
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  setPresentation(presentation) {
    this.commit();
    this.presentation = presentation;
    this.commit();
  }

  exportJSON() {
    return JSON.stringify(this.presentation, null, 2);
  }
}
