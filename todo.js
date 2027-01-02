/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT TO DO (todo.js)
 * ============================================================================
 * - Všechna jména, úkoly, seznamy a e-maily jsou smyšlené.
 * - Akce (action): todo_create_task, todo_set_due_date, todo_set_reminder,
 *   todo_set_recurrence, todo_share_list, todo_attach_file, todo_from_teams,
 *   todo_complete_task, todo_toggle_important, todo_add_to_my_day,
 *   todo_create_list, todo_move_task, todo_copy_task, todo_delete_task,
 *   todo_add_note, todo_open_view.
 * - Pravé tlačítko myši (contextmenu) na úkolech, e-mailech i seznamech.
 */

(function () {
    "use strict";

    window.SandboxModules = window.SandboxModules || {};

    function esc(text) {
        return String(text == null ? "" : text)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    const ICONS = {
        waffle: `<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="1" y="1" width="3" height="3" rx="0.5"/><rect x="6.5" y="1" width="3" height="3" rx="0.5"/><rect x="12" y="1" width="3" height="3" rx="0.5"/><rect x="1" y="6.5" width="3" height="3" rx="0.5"/><rect x="6.5" y="6.5" width="3" height="3" rx="0.5"/><rect x="12" y="6.5" width="3" height="3" rx="0.5"/><rect x="1" y="12" width="3" height="3" rx="0.5"/><rect x="6.5" y="12" width="3" height="3" rx="0.5"/><rect x="12" y="12" width="3" height="3" rx="0.5"/></svg>`,
        logo: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2.5 8.5L6.2 12.2L13.5 4.2"/></svg>`,
        search: `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5L14 14"/></svg>`,
        bell: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 2a3.5 3.5 0 0 0-3.5 3.5V9L3 11.5h10L11.5 9V5.5A3.5 3.5 0 0 0 8 2z"/><path d="M6.5 13a1.6 1.6 0 0 0 3 0"/></svg>`,
        gear: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="8" cy="8" r="2.2"/><path d="M8 1.5v1.6M8 12.9v1.6M1.5 8h1.6M12.9 8h1.6M3.4 3.4l1.1 1.1M11.5 11.5l1.1 1.1M12.6 3.4l-1.1 1.1M4.5 11.5l-1.1 1.1"/></svg>`,
        sun: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><circle cx="8" cy="8" r="3"/><path d="M8 1.5v1.5M8 13v1.5M1.5 8H3M13 8h1.5M3.4 3.4l1.1 1.1M11.5 11.5l1.1 1.1M12.6 3.4l-1.1 1.1M4.5 11.5l-1.1 1.1"/></svg>`,
        star: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" aria-hidden="true"><path d="M8 1.8l1.9 3.9 4.3.6-3.1 3 .7 4.3L8 11.5l-3.8 2.1.7-4.3-3.1-3 4.3-.6L8 1.8z"/></svg>`,
        calendar: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="3" width="12" height="11" rx="1.5"/><path d="M5 1.8v2.4M11 1.8v2.4M2 6.5h12"/></svg>`,
        user: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><circle cx="8" cy="5.2" r="2.6"/><path d="M2.8 13.8c.6-2.6 2.7-4 5.2-4s4.6 1.4 5.2 4"/></svg>`,
        flag: `<svg width="15" height="15" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><path d="M3 1.8v12.4h1.4V9.3h8.1l-1.8-3 1.8-3H4.4V1.8H3z"/></svg>`,
        home: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2.5 7.4L8 2.5l5.5 4.9V13.5h-3.6V9.6H6.1v3.9H2.5V7.4z"/></svg>`,
        list: `<svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><path d="M3 4h10M3 8h10M3 12h10"/></svg>`,
        grid: `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><rect x="2" y="2" width="5" height="5" rx="0.8"/><rect x="9" y="2" width="5" height="5" rx="0.8"/><rect x="2" y="9" width="5" height="5" rx="0.8"/><rect x="9" y="9" width="5" height="5" rx="0.8"/></svg>`,
        people: `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><circle cx="6" cy="5.5" r="2.2"/><path d="M1.8 13c.5-2.2 2.2-3.4 4.2-3.4s3.7 1.2 4.2 3.4"/><circle cx="11.2" cy="6" r="1.8"/><path d="M11 9.8c1.5.2 2.7 1.2 3.2 3.2"/></svg>`,
        plus: `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" aria-hidden="true"><path d="M8 2.5v11M2.5 8h11"/></svg>`,
        repeat: `<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12.5 6.2a4.8 4.8 0 0 0-8.6-1.4L2.5 6.5"/><path d="M2.5 3.5v3h3"/><path d="M3.5 9.8a4.8 4.8 0 0 0 8.6 1.4l1.4-1.7"/><path d="M13.5 12.5v-3h-3"/></svg>`
    };

    window.SandboxModules.todo = {
        state: null,
        container: null,
        callbacks: null,
        mission: null,
        _handlers: null,

        TODAY: "2026-11-11",
        TOMORROW: "2026-11-12",
        NEXT_MONDAY: "2026-11-16",

        DUE_OPTS: [
            { v: "today", l: "Dnes (st)" },
            { v: "tomorrow", l: "Zítra (čt)" },
            { v: "next_week", l: "Příští týden (po)" },
            { v: "custom", l: "Vybrat datum" }
        ],
        REMINDER_OPTS: [
            { v: "later_today", l: "Později dnes 18:00" },
            { v: "tomorrow_9", l: "Zítra čt, 9:00" },
            { v: "next_week_9", l: "Příští týden po, 9:00" },
            { v: "custom", l: "Vybrat datum a čas" }
        ],
        REPEAT_OPTS: [
            { v: "daily", l: "Denně" },
            { v: "weekdays", l: "Pracovní dny" },
            { v: "weekly", l: "Týdně" },
            { v: "monthly", l: "Měsíčně" },
            { v: "yearly", l: "Ročně" },
            { v: "custom", l: "Vlastní", sep: true }
        ],

        init(container, mission, callbacks) {
            this.destroy();
            this.container = container;
            this.callbacks = callbacks;
            this.mission = mission;

            this.state = {
                view: "list",          // myday | important | planned | assigned | flagged | list
                listId: "tasks",
                layout: "list",        // list | grid
                search: "",
                lists: [
                    { id: "tasks", name: "Úkoly", icon: "home", builtin: true },
                    { id: "team_list", name: "Týmové úkoly", icon: "list", section: "Týmové seznamy" },
                    { id: "weekend", name: "Nákupy na víkend", icon: "list" }
                ],
                sharedWith: {},        // { [listId]: [{ name, perm }] }
                tasks: [
                    { id: "t1", title: "Připravit osnovu workshopu o OneNote", listId: "tasks", important: false, myDay: false, due: null, reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null },
                    { id: "t2", title: "Zavolat dodavateli kancelářského papíru", listId: "tasks", important: false, myDay: false, due: "2026-11-09", reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null },
                    { id: "t3", title: "Objednat catering na firemní akci", listId: "tasks", important: false, myDay: false, due: null, reminder: null, repeat: "weekly", files: [], note: "", done: false, assignedBy: null },
                    { id: "t_backup", title: "Zkontrolovat zálohy", listId: "tasks", important: false, myDay: false, due: null, reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null },
                    { id: "t_budget", title: "Zkontrolovat rozpočet projektu", listId: "tasks", important: false, myDay: false, due: null, reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null },
                    { id: "t4", title: "Zkontrolovat rozpočet na 4. čtvrtletí", listId: "team_list", important: true, myDay: true, due: "2026-11-11", reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: "Martin Svoboda" },
                    { id: "t5", title: "Aktualizovat seznam školicích kurzů", listId: "tasks", important: false, myDay: true, due: "2026-11-13", reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null },
                    { id: "t6", title: "Koupit kávu a sušenky na pátek", listId: "weekend", important: false, myDay: false, due: null, reminder: null, repeat: null, files: [], note: "", done: true, assignedBy: null },
                    { id: "t7", title: "Odeslat zápis z porady oddělení", listId: "tasks", important: true, myDay: false, due: null, reminder: null, repeat: null, files: [], note: "", done: false, assignedBy: null }
                ],
                emails: [
                    { id: "e1", subject: "Podklady k náborovému workshopu", from: "Petra Nováková" },
                    { id: "e2", subject: "Termín kontroly bezpečnostních pravidel", from: "Ondřej Kučera" }
                ],
                suggestions: [
                    { id: "s1", source: "Teams", from: "Lucie Hejdová", text: "Mohl(a) bys připravit závěrečnou prezentaci pro tým?" },
                    { id: "s2", source: "Teams", from: "Tomáš Vlček", text: "Pošli prosím aktualizované číslo účtu na služební cesty." }
                ],
                draft: { title: "", due: null, reminder: null, repeat: null },
                selectedTaskId: null,
                popover: null,      // { type: "due" | "reminder" | "repeat", taskId, anchor }
                modal: null,        // { type: "share" | "newlist" | "renamelist" | "attach", ... }
                ctx: null,          // { x, y, kind: "task" | "email" | "list", id, sub }
                completedOpen: false
            };

            this.bindEvents();
            this.render();
        },

        destroy() {
            if (this.container && this._handlers) {
                this.container.removeEventListener("click", this._handlers.click);
                this.container.removeEventListener("contextmenu", this._handlers.contextmenu);
                this.container.removeEventListener("input", this._handlers.input);
                this.container.removeEventListener("change", this._handlers.change);
                this.container.removeEventListener("keydown", this._handlers.keydown);
            }
            if (this._handlers && this._handlers.docKeydown) {
                document.removeEventListener("keydown", this._handlers.docKeydown);
            }
            this._handlers = null;
            this.container = null;
            this.callbacks = null;
            this.mission = null;
            this.state = null;
        },

        emit(payload) {
            this.callbacks?.onAction?.(payload);
        },

        find(id) {
            return this.state.tasks.find(t => t.id === id);
        },

        findList(id) {
            return this.state.lists.find(l => l.id === id);
        },

        iconHtml(name) {
            return ICONS[name] || ICONS.list;
        },

        matchesView(t, view, listId) {
            switch (view) {
                case "myday": return t.myDay;
                case "important": return t.important;
                case "planned": return !!t.due;
                case "assigned": return !!t.assignedBy;
                case "list": return t.listId === listId;
                default: return false;
            }
        },

        matchesSearch(text) {
            const q = (this.state.search || "").trim().toLocaleLowerCase("cs");
            if (!q) return true;
            return String(text || "").toLocaleLowerCase("cs").includes(q);
        },

        countView(view, listId) {
            return this.state.tasks.filter(t => !t.done && this.matchesView(t, view, listId)).length;
        },

        labelDue(iso) {
            if (!iso) return "";
            if (iso === this.TODAY) return "Dnes";
            if (iso === this.TOMORROW) return "Zítra";
            const p = iso.split("-");
            return `${parseInt(p[2], 10)}. ${parseInt(p[1], 10)}.`;
        },

        labelOf(opts, value) {
            const o = opts.find(x => x.v === value);
            return o ? o.l : "Vlastní";
        },

        viewTitleHtml() {
            const s = this.state;
            const titles = {
                myday: [ICONS.sun, "Můj den"],
                important: [ICONS.star, "Důležité"],
                planned: [ICONS.calendar, "Plánované úkoly"],
                assigned: [ICONS.user, "Mám přiřazeno"],
                flagged: [ICONS.flag, "E-mail označený příznakem"]
            };
            if (s.view !== "list") {
                const [ic, label] = titles[s.view];
                return `<h1 class="td-title${s.view === "flagged" ? " td-title-flagged" : ""}">${ic}<span>${label}</span></h1>`;
            }
            const l = this.findList(s.listId) || s.lists[0];
            return `<h1 class="td-title">${this.iconHtml(l.icon)}<span>${esc(l.name)}</span></h1>`;
        },

        render() {
            if (!this.container || !this.state) return;
            const s = this.state;
            this.container.innerHTML = `
                <div class="td-app" id="td-root">
                    <header class="td-topbar">
                        <button class="td-waffle" data-td-act="info-more" title="Aplikace Microsoft 365" aria-label="Aplikace">${ICONS.waffle}</button>
                        <div class="td-brand"><span class="td-brand-logo">${ICONS.logo}</span><span>To Do</span></div>
                        <div class="td-search">
                            <span class="td-search-ic">${ICONS.search}</span>
                            <input class="td-search-input" type="text" data-td-input="search" placeholder="Hledat v úkolech..." value="${esc(s.search)}" aria-label="Hledat v úkolech">
                            <button class="td-search-clear" data-td-act="search-clear" title="Vymazat hledání" aria-label="Vymazat hledání"${s.search ? "" : ' style="display:none"'}>✕</button>
                        </div>
                        <div class="td-top-icons">
                            <button class="td-top-btn" data-td-act="info-more" title="Oznámení" aria-label="Oznámení">${ICONS.bell}</button>
                            <button class="td-top-btn" data-td-act="info-more" title="Nastavení" aria-label="Nastavení">${ICONS.gear}</button>
                            <span class="td-avatar" title="Jan Svoboda">JS</span>
                        </div>
                    </header>
                    <div class="td-body">
                        ${this.renderSidebar()}
                        <main class="td-main">
                            ${this.renderMainHead()}
                            ${s.view === "flagged" ? "" : this.renderAddBar()}
                            <div class="td-content-slot">
                                ${this.renderContentSlot()}
                            </div>
                        </main>
                        ${this.renderRightPane()}
                    </div>
                    ${this.renderPopover()}
                    ${this.renderModal()}
                    ${this.renderCtx()}
                </div>
            `;
            this.positionFloating();
        },

        positionFloating() {
            if (!this.container || !this.state) return;
            const pad = 4;

            const ctxEl = this.container.querySelector(".td-ctx");
            if (ctxEl && this.state.ctx) {
                const r = ctxEl.getBoundingClientRect();
                const maxX = Math.max(pad, window.innerWidth - r.width - pad);
                const maxY = Math.max(pad, window.innerHeight - r.height - pad);
                const x = Math.min(Math.max(pad, this.state.ctx.x), maxX);
                const y = Math.min(Math.max(pad, this.state.ctx.y), maxY);
                ctxEl.style.left = `${x}px`;
                ctxEl.style.top = `${y}px`;
            }

            const popEl = this.container.querySelector(".td-popover");
            if (popEl && this.state.popover) {
                const r = popEl.getBoundingClientRect();
                const anchor = this.state.popover.anchor;
                let left = anchor ? anchor.left : (window.innerWidth - r.width) / 2;
                let top = anchor ? anchor.bottom + 6 : 140;
                if (anchor && top + r.height > window.innerHeight - pad) {
                    const above = anchor.top - r.height - 6;
                    if (above >= pad) top = above;
                }
                const maxX = Math.max(pad, window.innerWidth - r.width - pad);
                const maxY = Math.max(pad, window.innerHeight - r.height - pad);
                left = Math.min(Math.max(pad, left), maxX);
                top = Math.min(Math.max(pad, top), maxY);
                popEl.style.left = `${left}px`;
                popEl.style.top = `${top}px`;
            }
        },

        renderSidebar() {
            const s = this.state;
            const nav = [
                ["myday", ICONS.sun, "Můj den", this.countView("myday"), ""],
                ["important", ICONS.star, "Důležité", this.countView("important"), ""],
                ["planned", ICONS.calendar, "Plánované úkoly", this.countView("planned"), ""],
                ["assigned", ICONS.user, "Mám přiřazeno", this.countView("assigned"), ""],
                ["flagged", ICONS.flag, "E-mail označený příznakem", s.emails.length, "flagged"]
            ];
            const navHtml = nav.map(([v, ic, label, n, kind]) => {
                const isFlagged = kind === "flagged";
                const cls = [
                    "td-nav-item",
                    s.view === v ? "active" : "",
                    isFlagged ? "td-nav-flagged" : "",
                    isFlagged && n ? "has-items" : ""
                ].filter(Boolean).join(" ");
                const countHtml = n
                    ? `<span class="${isFlagged ? "td-badge-flag" : "td-nav-count"}">${n}</span>`
                    : "";
                return `
                    <button class="${cls}" data-td-view="${v}">
                        <span class="td-nav-ic">${ic}</span>
                        <span class="td-nav-label">${label}</span>
                        ${countHtml}
                    </button>`;
            }).join("");

            const listHtml = (l) => {
                const shared = s.sharedWith[l.id] && s.sharedWith[l.id].length > 0;
                return `
                    <button class="td-nav-item${s.view === "list" && s.listId === l.id ? " active" : ""}" data-td-list="${esc(l.id)}" title="${esc(l.name)}${shared ? " (sdílený seznam)" : ""}">
                        <span class="td-nav-ic">${this.iconHtml(l.icon)}</span>
                        <span class="td-nav-label">${esc(l.name)}</span>
                        ${shared ? `<span class="td-nav-shared-ic" title="Sdíleno">${ICONS.people}</span>` : ""}
                        <span class="td-nav-count">${this.countView("list", l.id)}</span>
                    </button>`;
            };

            const plain = s.lists.filter(l => !l.section);
            const sectioned = s.lists.filter(l => l.section === "Týmové seznamy");
            return `
                <aside class="td-sidebar">
                    <div class="td-side-top"><span>Seznamy</span></div>
                    ${navHtml}
                    <div class="td-nav-divider"></div>
                    ${plain.map(listHtml).join("")}
                    ${sectioned.length ? `<div class="td-section-head">⌄ Týmové seznamy</div>${sectioned.map(listHtml).join("")}` : ""}
                    <button class="td-nav-item td-new-list" data-td-act="new-list"><span class="td-nav-ic">${ICONS.plus}</span><span class="td-nav-label">Nový seznam</span></button>
                </aside>`;
        },

        renderMainHead() {
            const s = this.state;
            const sharedList = s.view === "list" ? (s.sharedWith[s.listId] || []) : [];
            const isShared = sharedList.length > 0;
            return `
                <div class="td-main-head">
                    <div class="td-title-row">
                        ${this.viewTitleHtml()}
                        ${isShared ? `<span class="td-shared-pill">${ICONS.people} Sdíleno (${sharedList.length})</span>` : ""}
                        <button class="td-icon-btn" data-td-act="info-more" title="Další možnosti">⋯</button>
                        ${s.view === "list" ? `<button class="td-share-btn${isShared ? " is-shared" : ""}" data-td-act="share-list">${ICONS.people} ${isShared ? "Sdíleno" : "Sdílet"}</button>` : ""}
                    </div>
                    ${isShared ? `<div class="td-shared-banner">${ICONS.people}<span>Seznam je sdílen s: <strong>${sharedList.map(p => esc(p.name)).join(", ")}</strong></span></div>` : ""}
                    <div class="td-tabs-row">
                        <div class="td-tabs">
                            <button class="td-tab${s.layout === "list" ? " active" : ""}" data-td-layout="list">${ICONS.list} Seznam</button>
                            <button class="td-tab${s.layout === "grid" ? " active" : ""}" data-td-layout="grid">${ICONS.grid} Mřížka</button>
                        </div>
                        <div class="td-sort">
                            <button class="td-sort-btn" data-td-act="info-sort">Řadit</button>
                            <button class="td-sort-btn" data-td-act="info-group">Skupina</button>
                        </div>
                    </div>
                </div>`;
        },

        renderAddBar() {
            const d = this.state.draft;
            return `
                <div class="td-add-bar">
                    <div class="td-add-row">
                        <span class="td-add-circle" aria-hidden="true"></span>
                        <input class="td-add-input" data-td-input="title" placeholder="Přidat úkol" value="${esc(d.title)}">
                        <button class="td-add-btn" data-td-act="add-task"${d.title.trim() ? "" : " disabled"}>Přidat</button>
                    </div>
                    <div class="td-add-tools">
                        <button class="td-tool${d.due ? " on" : ""}" data-td-pop="due" title="Přidat termín splnění">${ICONS.calendar}<span>${d.due ? this.labelDue(d.due) : "Termín"}</span></button>
                        <button class="td-tool${d.reminder ? " on" : ""}" data-td-pop="reminder" title="Připomenout mě">${ICONS.bell}<span>${d.reminder ? this.labelOf(this.REMINDER_OPTS, d.reminder) : "Připomenout mě"}</span></button>
                        <button class="td-tool${d.repeat ? " on" : ""}" data-td-pop="repeat" title="Opakovat">${ICONS.repeat}<span>${d.repeat ? this.labelOf(this.REPEAT_OPTS, d.repeat) : "Opakovat"}</span></button>
                    </div>
                </div>`;
        },

        renderContentSlot() {
            const s = this.state;
            const q = (s.search || "").trim();
            const banner = q
                ? `<div class="td-search-banner"><span>Výsledky hledání pro „<strong>${esc(q)}</strong>“</span><button class="td-link-btn" data-td-act="search-clear">Zrušit filtr</button></div>`
                : "";
            return banner + (s.view === "flagged" ? this.renderEmails() : this.renderContent());
        },

        renderContent() {
            const s = this.state;
            const q = (s.search || "").trim();
            const base = q
                ? s.tasks.filter(t => this.matchesSearch(t.title) || this.matchesSearch(t.note))
                : s.tasks.filter(t => this.matchesView(t, s.view, s.listId));
            const open = base.filter(t => !t.done);
            const done = base.filter(t => t.done);

            let body;
            if (!open.length) {
                body = `<div class="td-empty">${q ? "Žádné úkoly neodpovídají hledanému výrazu." : "Tady zatím nic není. Přidej první úkol nahoře."}</div>`;
            } else if (s.view === "planned" && !q) {
                body = this.groupPlanned(open);
            } else {
                body = open.map(t => this.renderTask(t)).join("");
            }

            const doneHtml = done.length ? `
                <div class="td-done-section">
                    <div class="td-done-head" data-td-act="toggle-completed">${s.completedOpen ? "⌄" : "›"} Dokončeno ${done.length}</div>
                    ${s.completedOpen ? `<div class="td-tasks td-layout-${s.layout}">${done.map(t => this.renderTask(t)).join("")}</div>` : ""}
                </div>` : "";

            return `<div class="td-tasks td-layout-${s.layout}">${body}</div>${doneHtml}`;
        },

        groupPlanned(open) {
            const groups = { "Dříve": [], "Dnes": [], "Zítra": [], "Později": [] };
            open.forEach(t => {
                if (t.due < this.TODAY) groups["Dříve"].push(t);
                else if (t.due === this.TODAY) groups["Dnes"].push(t);
                else if (t.due === this.TOMORROW) groups["Zítra"].push(t);
                else groups["Později"].push(t);
            });
            return Object.keys(groups).filter(k => groups[k].length).map(k => `
                <div class="td-group-head">${k} <span>${groups[k].length}</span></div>
                ${groups[k].map(t => this.renderTask(t)).join("")}`).join("");
        },

        renderTask(t) {
            const sel = this.state.selectedTaskId === t.id;
            const overdue = t.due && t.due < this.TODAY && !t.done;
            const listObj = this.findList(t.listId);
            const showListTag = (this.state.view !== "list" || (this.state.search || "").trim()) && listObj;
            const meta = [
                showListTag ? `<span class="td-meta">${esc(listObj.name)}</span>` : "",
                t.myDay ? `<span class="td-meta">☀ Můj den</span>` : "",
                t.due ? `<span class="td-due${overdue ? " td-overdue" : ""}">📅 ${this.labelDue(t.due)}</span>` : "",
                t.reminder ? `<span class="td-meta">🔔 ${this.labelOf(this.REMINDER_OPTS, t.reminder)}</span>` : "",
                t.repeat ? `<span class="td-meta">🔁 ${this.labelOf(this.REPEAT_OPTS, t.repeat)}</span>` : "",
                t.files.length ? `<span class="td-meta">📎 ${t.files.length}</span>` : "",
                t.assignedBy ? `<span class="td-meta">👤 Přiřadil(a) ${esc(t.assignedBy)}</span>` : ""
            ].join("");
            return `
                <div class="td-task${t.done ? " td-done" : ""}${sel ? " td-selected" : ""}" data-td-task="${esc(t.id)}">
                    <button class="td-check${t.done ? " is-done" : ""}" data-td-check="${esc(t.id)}" title="${t.done ? "Označit jako nedokončené" : "Označit jako dokončené"}">${t.done ? "✓" : ""}</button>
                    <div class="td-task-main">
                        <div class="td-task-title">${esc(t.title)}</div>
                        ${meta ? `<div class="td-task-meta">${meta}</div>` : ""}
                    </div>
                    <button class="td-star${t.important ? " on" : ""}" data-td-star="${esc(t.id)}" title="${t.important ? "Odebrat důležitost" : "Označit jako důležité"}">${t.important ? "★" : "☆"}</button>
                </div>`;
        },

        renderEmails() {
            const s = this.state;
            const list = s.emails.filter(e => this.matchesSearch(e.subject) || this.matchesSearch(e.from));
            if (!list.length) return `<div class="td-empty">Žádné e-maily s příznakem.</div>`;
            return `<div class="td-tasks td-layout-list">${list.map(e => `
                <div class="td-task td-email" data-td-email="${esc(e.id)}">
                    <span class="td-flag">${ICONS.flag}</span>
                    <div class="td-task-main">
                        <div class="td-task-title">${esc(e.subject)}</div>
                        <div class="td-task-meta"><span class="td-meta">✉ ${esc(e.from)}</span></div>
                    </div>
                    <button class="td-tiny-btn" data-td-email-add="${esc(e.id)}">Přidat do Úkolů</button>
                </div>`).join("")}</div>`;
        },

        renderRightPane() {
            const s = this.state;
            const t = s.selectedTaskId ? this.find(s.selectedTaskId) : null;
            if (t) {
                return `
                    <aside class="td-detail">
                        <div class="td-detail-topbar">
                            <span class="td-detail-caption">Detail úkolu</span>
                            <button class="td-detail-close" data-td-act="close-detail" title="Zavřít detail úkolu" aria-label="Zavřít detail úkolu">✕</button>
                        </div>
                        <div class="td-detail-head">
                            <button class="td-check${t.done ? " is-done" : ""}" data-td-check="${esc(t.id)}" title="${t.done ? "Označit jako nedokončené" : "Označit jako dokončené"}">${t.done ? "✓" : ""}</button>
                            <span class="td-detail-title">${esc(t.title)}</span>
                            <button class="td-star${t.important ? " on" : ""}" data-td-star="${esc(t.id)}" title="${t.important ? "Odebrat důležitost" : "Označit jako důležité"}">${t.important ? "★" : "☆"}</button>
                        </div>
                        <div class="td-detail-row${t.myDay ? " is-on" : ""}" data-td-myday="${esc(t.id)}">☀ ${t.myDay ? "Přidáno do Můj den" : "Přidat do zobrazení Můj den"}</div>
                        <div class="td-detail-row${t.due ? " is-on" : ""}" data-td-pop="due" data-td-task="${esc(t.id)}">📅 Termín splnění <span>${t.due ? this.labelDue(t.due) : "Přidat"}</span></div>
                        <div class="td-detail-row${t.reminder ? " is-on" : ""}" data-td-pop="reminder" data-td-task="${esc(t.id)}">🔔 Připomenout mě <span>${t.reminder ? this.labelOf(this.REMINDER_OPTS, t.reminder) : "Přidat"}</span></div>
                        <div class="td-detail-row${t.repeat ? " is-on" : ""}" data-td-pop="repeat" data-td-task="${esc(t.id)}">🔁 Opakovat <span>${t.repeat ? this.labelOf(this.REPEAT_OPTS, t.repeat) : "Nikdy"}</span></div>
                        <div class="td-detail-section">Přílohy</div>
                        ${t.files.map(f => `<div class="td-detail-file">📎 ${esc(f)}</div>`).join("")}
                        <button class="td-detail-btn" data-td-act="attach" data-td-task="${esc(t.id)}">📎 Přidat soubor</button>
                        <div class="td-detail-section">Poznámka</div>
                        <textarea class="td-note" data-td-input="note" data-td-note-task="${esc(t.id)}" placeholder="Přidat poznámku">${esc(t.note)}</textarea>
                        <button class="td-detail-btn td-danger" data-td-act="delete-task" data-td-task="${esc(t.id)}">🗑 Odstranit úkol</button>
                    </aside>`;
            }
            if (s.view === "myday") {
                const recent = s.tasks.filter(x => !x.done).slice(-3).reverse();
                return `
                    <aside class="td-right">
                        <div class="td-right-head">Návrhy</div>
                        ${s.suggestions.length
                            ? s.suggestions.map(g => `
                                <div class="td-sugg">
                                    <div class="td-sugg-src">${esc(g.source)} · ${esc(g.from)}</div>
                                    <div class="td-sugg-text">${esc(g.text)}</div>
                                    <button class="td-sugg-add" data-td-teams="${esc(g.id)}" title="Přidat do Úkolů">+</button>
                                </div>`).join("")
                            : `<div class="td-empty">Všechny návrhy jsou zpracované.</div>`}
                        <div class="td-right-head">Naposledy přidané</div>
                        ${recent.map(x => `<div class="td-recent">${esc(x.title)}</div>`).join("")}
                    </aside>`;
            }
            return "";
        },

        renderPopover() {
            const p = this.state.popover;
            if (!p) return "";
            const opts = p.type === "due" ? this.DUE_OPTS : p.type === "reminder" ? this.REMINDER_OPTS : this.REPEAT_OPTS;
            const head = { due: "Přidat termín splnění", reminder: "Připomenout mě", repeat: "Opakovat" }[p.type];
            return `
                <div class="td-backdrop td-backdrop-clear" data-td-act="close-modal"></div>
                <div class="td-popover td-pop-${p.type}">
                    <div class="td-pop-head">${head}</div>
                    ${opts.map(o => `${o.sep ? `<div class="td-pop-sep"></div>` : ""}<button class="td-pop-item" data-td-pop-val="${o.v}">${esc(o.l)}</button>`).join("")}
                </div>`;
        },

        renderModal() {
            const m = this.state.modal;
            if (!m) return "";
            let inner = "";
            if (m.type === "share") {
                const l = this.findList(m.listId);
                const shared = this.state.sharedWith[m.listId] || [];
                inner = `
                    <div class="td-modal-head">Sdílet seznam „${esc(l ? l.name : "")}“ <button class="td-x" data-td-act="close-modal">✕</button></div>
                    <label class="td-label">Komu chceš seznam sdílet?</label>
                    <input class="td-input" data-td-input="share" value="${esc(m.value)}" placeholder="Jméno nebo e-mail kolegy">
                    <label class="td-label">Oprávnění</label>
                    <select class="td-select" data-td-input="perm">
                        <option value="edit"${m.perm === "edit" ? " selected" : ""}>Může upravovat</option>
                        <option value="view"${m.perm === "view" ? " selected" : ""}>Může zobrazit</option>
                    </select>
                    ${shared.length ? `
                        <div class="td-shared-list">
                            <div class="td-label" style="margin:2px 0;">Již sdíleno s:</div>
                            ${shared.map(p => `<div class="td-shared-row"><span>${esc(p.name)}</span><span>${p.perm === "edit" ? "Může upravovat" : "Může zobrazit"}</span></div>`).join("")}
                        </div>` : ""}
                    <div class="td-modal-actions">
                        <button class="td-btn-secondary" data-td-act="close-modal">Zrušit</button>
                        <button class="td-btn-primary" data-td-act="share-go">Sdílet</button>
                    </div>`;
            } else if (m.type === "newlist") {
                inner = `
                    <div class="td-modal-head">Nový seznam <button class="td-x" data-td-act="close-modal">✕</button></div>
                    <input class="td-input" data-td-input="newlist" value="${esc(m.value)}" placeholder="Název seznamu">
                    <div class="td-modal-actions">
                        <button class="td-btn-secondary" data-td-act="close-modal">Zrušit</button>
                        <button class="td-btn-primary" data-td-act="newlist-go">Vytvořit</button>
                    </div>`;
            } else if (m.type === "renamelist") {
                inner = `
                    <div class="td-modal-head">Přejmenovat seznam <button class="td-x" data-td-act="close-modal">✕</button></div>
                    <input class="td-input" data-td-input="renamelist" value="${esc(m.value)}" placeholder="Nový název seznamu">
                    <div class="td-modal-actions">
                        <button class="td-btn-secondary" data-td-act="close-modal">Zrušit</button>
                        <button class="td-btn-primary" data-td-act="renamelist-go">Uložit</button>
                    </div>`;
            } else if (m.type === "attach") {
                const files = ["Zápis_z_porady.docx", "Rozpočet_Q4.xlsx", "Prezentace_workshop.pptx", "Osnova_workshop.docx"];
                inner = `
                    <div class="td-modal-head">Přidat soubor k úkolu <button class="td-x" data-td-act="close-modal">✕</button></div>
                    <label class="td-label">Název souboru</label>
                    <input class="td-input" data-td-input="attach" value="${esc(m.value || "")}" placeholder="Např. Osnova_workshop.docx">
                    <div class="td-modal-actions">
                        <button class="td-btn-secondary" data-td-act="close-modal">Zrušit</button>
                        <button class="td-btn-primary" data-td-act="attach-go">Přidat</button>
                    </div>
                    <label class="td-label">Nedávné soubory</label>
                    ${files.map(f => `<button class="td-file-btn" data-td-attach-file="${esc(f)}">📎 ${esc(f)}</button>`).join("")}`;
            }
            return `<div class="td-backdrop" data-td-act="close-modal"></div><div class="td-modal">${inner}</div>`;
        },

        renderCtx() {
            const c = this.state.ctx;
            if (!c) return "";
            const style = `left:${c.x}px; top:${c.y}px;`;
            if (c.kind === "email") {
                return `
                    <div class="td-ctx" style="${style}">
                        <div class="td-ctx-item" data-td-ctx="email-add">Přidat do Úkolů</div>
                        <div class="td-ctx-sep"></div>
                        <div class="td-ctx-item" data-td-ctx="email-unflag">Odebrat příznak</div>
                    </div>`;
            }
            if (c.kind === "list") {
                const l = this.findList(c.id);
                if (!l) return "";
                return `
                    <div class="td-ctx" style="${style}">
                        <div class="td-ctx-item" data-td-ctx="list-share">Sdílet seznam…</div>
                        <div class="td-ctx-item" data-td-ctx="list-rename">Přejmenovat seznam…</div>
                        ${!l.builtin ? `<div class="td-ctx-sep"></div><div class="td-ctx-item td-ctx-danger" data-td-ctx="list-delete">Odstranit seznam</div>` : ""}
                    </div>`;
            }
            const t = this.find(c.id);
            if (!t) return "";
            const subList = (mode) => c.sub === mode ? `
                <div class="td-ctx-sub">
                    ${this.state.lists.map(l => `<div class="td-ctx-item" data-td-ctx-list="${esc(l.id)}" data-td-mode="${mode}">${esc(l.name)}</div>`).join("")}
                </div>` : "";
            const subReminder = c.sub === "reminder" ? `
                <div class="td-ctx-sub">
                    ${this.REMINDER_OPTS.map(o => `<div class="td-ctx-item" data-td-ctx-opt="reminder" data-td-val="${o.v}">${esc(o.l)}</div>`).join("")}
                </div>` : "";
            const subRepeat = c.sub === "repeat" ? `
                <div class="td-ctx-sub">
                    ${this.REPEAT_OPTS.map(o => `<div class="td-ctx-item" data-td-ctx-opt="repeat" data-td-val="${o.v}">${esc(o.l)}</div>`).join("")}
                </div>` : "";
            return `
                <div class="td-ctx" style="${style}">
                    <div class="td-ctx-item" data-td-ctx="myday">${t.myDay ? "Odebrat z Můj den" : "Přidat do zobrazení Můj den"}</div>
                    <div class="td-ctx-item" data-td-ctx="important">${t.important ? "Odebrat důležitost" : "Označit jako důležité"}</div>
                    <div class="td-ctx-item" data-td-ctx="done">${t.done ? "Označit jako nedokončené" : "Označit jako dokončené"}</div>
                    <div class="td-ctx-sep"></div>
                    <div class="td-ctx-item" data-td-ctx="due-today">Termín splnění: dnes</div>
                    <div class="td-ctx-item" data-td-ctx="due-tomorrow">Termín splnění: zítra</div>
                    ${t.due ? `<div class="td-ctx-item" data-td-ctx="due-clear">Odebrat termín splnění</div>` : ""}
                    <div class="td-ctx-item td-has-sub" data-td-sub="reminder">Připomenout mě <span>${c.sub === "reminder" ? "⌄" : "›"}</span></div>
                    ${subReminder}
                    <div class="td-ctx-item td-has-sub" data-td-sub="repeat">Opakovat <span>${c.sub === "repeat" ? "⌄" : "›"}</span></div>
                    ${subRepeat}
                    <div class="td-ctx-sep"></div>
                    <div class="td-ctx-item" data-td-ctx="new-list">Vytvořit z tohoto úkolu nový seznam…</div>
                    <div class="td-ctx-item td-has-sub" data-td-sub="move">Přesunout úkol do… <span>${c.sub === "move" ? "⌄" : "›"}</span></div>
                    ${subList("move")}
                    <div class="td-ctx-item td-has-sub" data-td-sub="copy">Kopírovat úkol do… <span>${c.sub === "copy" ? "⌄" : "›"}</span></div>
                    ${subList("copy")}
                    <div class="td-ctx-sep"></div>
                    <div class="td-ctx-item td-ctx-danger" data-td-ctx="delete">Odstranit úkol</div>
                </div>`;
        },

        bindEvents() {
            const root = this.container;
            const onClick = (e) => this.handleClick(e);
            const onContextMenu = (e) => this.handleContextMenu(e);
            const onInput = (e) => this.handleInput(e);
            const onChange = (e) => this.handleChange(e);
            const onKeyDown = (e) => this.handleKeyDown(e);
            const onDocKeyDown = (e) => {
                if (!this.state || e.key !== "Escape") return;
                if (this.state.ctx) {
                    this.state.ctx = null;
                    this.render();
                } else if (this.state.popover) {
                    this.state.popover = null;
                    this.render();
                } else if (this.state.modal) {
                    this.state.modal = null;
                    this.render();
                } else if (this.state.selectedTaskId) {
                    this.state.selectedTaskId = null;
                    this.render();
                }
            };

            this._handlers = {
                click: onClick,
                contextmenu: onContextMenu,
                input: onInput,
                change: onChange,
                keydown: onKeyDown,
                docKeydown: onDocKeyDown
            };

            root.addEventListener("click", onClick);
            root.addEventListener("contextmenu", onContextMenu);
            root.addEventListener("input", onInput);
            root.addEventListener("change", onChange);
            root.addEventListener("keydown", onKeyDown);
            document.addEventListener("keydown", onDocKeyDown);
        },

        handleClick(e) {
            const s = this.state;
            if (!s) return;
            const hit = (sel) => e.target.closest(sel);
            let x;

            if ((x = hit("[data-td-sub]")) && s.ctx) {
                const mode = x.dataset.tdSub;
                s.ctx.sub = s.ctx.sub === mode ? null : mode;
                return this.render();
            }
            if ((x = hit("[data-td-ctx-opt]")) && s.ctx) {
                const taskId = s.ctx.id;
                s.ctx = null;
                this.applyOption(x.dataset.tdCtxOpt, x.dataset.tdVal, taskId);
                return this.render();
            }
            if ((x = hit("[data-td-ctx-list]")) && s.ctx) {
                this.moveOrCopy(x.dataset.tdMode, x.dataset.tdCtxList);
                return this.render();
            }
            if ((x = hit("[data-td-ctx]")) && s.ctx) {
                this.ctxAction(x.dataset.tdCtx);
                return this.render();
            }
            if ((x = hit("[data-td-check]"))) {
                const t = this.find(x.dataset.tdCheck);
                if (!t) return;
                t.done = !t.done;
                this.emit({ action: "todo_complete_task", value: t.done, taskId: t.id });
                return this.render();
            }
            if ((x = hit("[data-td-star]"))) {
                const t = this.find(x.dataset.tdStar);
                if (!t) return;
                t.important = !t.important;
                this.emit({ action: "todo_toggle_important", value: t.important, taskId: t.id });
                return this.render();
            }
            if ((x = hit("[data-td-myday]"))) {
                const t = this.find(x.dataset.tdMyday);
                if (!t) return;
                t.myDay = !t.myDay;
                this.emit({ action: "todo_add_to_my_day", value: t.myDay, taskId: t.id });
                return this.render();
            }
            if ((x = hit("[data-td-pop-val]")) && s.popover) {
                const p = s.popover;
                s.popover = null;
                this.applyOption(p.type, x.dataset.tdPopVal, p.taskId);
                return this.render();
            }
            if ((x = hit("[data-td-pop]"))) {
                const rect = x.getBoundingClientRect();
                s.popover = {
                    type: x.dataset.tdPop,
                    taskId: x.dataset.tdTask || null,
                    anchor: { left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom }
                };
                return this.render();
            }
            if ((x = hit("[data-td-attach-file]")) && s.modal) {
                const fileName = x.dataset.tdAttachFile;
                const t = this.find(s.modal.taskId);
                if (t) t.files.push(fileName);
                s.modal = null;
                this.emit({ action: "todo_attach_file", value: fileName, taskId: t ? t.id : null });
                return this.render();
            }
            if ((x = hit("[data-td-teams]"))) {
                const g = s.suggestions.find(y => y.id === x.dataset.tdTeams);
                if (!g) return;
                s.suggestions = s.suggestions.filter(y => y !== g);
                this.addTask(g.text, "tasks", {});
                this.emit({ action: "todo_from_teams", source: "teams", value: g.text });
                return this.render();
            }
            if ((x = hit("[data-td-email-add]"))) {
                const e1 = s.emails.find(y => y.id === x.dataset.tdEmailAdd);
                if (!e1) return;
                this.addTask(e1.subject, "tasks", {});
                this.emit({ action: "todo_from_teams", source: "email", value: e1.subject });
                return this.render();
            }
            if ((x = hit("[data-td-view]"))) {
                s.view = x.dataset.tdView;
                s.selectedTaskId = null;
                s.ctx = null;
                this.emit({ action: "todo_open_view", value: s.view });
                return this.render();
            }
            if ((x = hit("[data-td-list]"))) {
                s.view = "list";
                s.listId = x.dataset.tdList;
                s.selectedTaskId = null;
                s.ctx = null;
                this.emit({ action: "todo_open_view", value: "list:" + s.listId });
                return this.render();
            }
            if ((x = hit("[data-td-layout]"))) {
                s.layout = x.dataset.tdLayout;
                return this.render();
            }
            if ((x = hit("[data-td-act]"))) {
                this.handleAct(x.dataset.tdAct, x);
                return;
            }
            if ((x = hit(".td-task[data-td-task]"))) {
                s.selectedTaskId = s.selectedTaskId === x.dataset.tdTask ? null : x.dataset.tdTask;
                s.ctx = null;
                return this.render();
            }
            if (s.ctx) {
                s.ctx = null;
                this.render();
            }
        },

        handleContextMenu(e) {
            const taskEl = e.target.closest(".td-task[data-td-task]");
            const emailEl = e.target.closest(".td-email[data-td-email]");
            const listEl = e.target.closest("[data-td-list]");
            if (!taskEl && !emailEl && !listEl) return;
            e.preventDefault();
            const s = this.state;
            if (taskEl) {
                s.ctx = { x: e.clientX, y: e.clientY, kind: "task", id: taskEl.dataset.tdTask, sub: null };
            } else if (emailEl) {
                s.ctx = { x: e.clientX, y: e.clientY, kind: "email", id: emailEl.dataset.tdEmail, sub: null };
            } else {
                s.ctx = { x: e.clientX, y: e.clientY, kind: "list", id: listEl.dataset.tdList, sub: null };
            }
            this.render();
        },

        handleInput(e) {
            const k = e.target.dataset && e.target.dataset.tdInput;
            const s = this.state;
            if (!k || !s) return;
            if (k === "title") {
                s.draft.title = e.target.value;
                const btn = this.container.querySelector('[data-td-act="add-task"]');
                if (btn) btn.disabled = !e.target.value.trim();
            } else if (k === "search") {
                s.search = e.target.value;
                const slot = this.container.querySelector(".td-content-slot");
                if (slot) slot.innerHTML = this.renderContentSlot();
                const clearBtn = this.container.querySelector('[data-td-act="search-clear"]');
                if (clearBtn) clearBtn.style.display = s.search ? "" : "none";
            } else if ((k === "share" || k === "newlist" || k === "renamelist" || k === "attach") && s.modal) {
                s.modal.value = e.target.value;
            }
        },

        handleChange(e) {
            const k = e.target.dataset && e.target.dataset.tdInput;
            const s = this.state;
            if (!s) return;
            if (k === "perm" && s.modal) {
                s.modal.perm = e.target.value;
            } else if (k === "note") {
                const t = this.find(e.target.dataset.tdNoteTask);
                if (!t) return;
                t.note = e.target.value;
                this.emit({ action: "todo_add_note", value: e.target.value, taskId: t.id });
            }
        },

        handleKeyDown(e) {
            if (!e.target.dataset) return;
            if (e.key === "Escape") {
                const s = this.state;
                if (s.ctx || s.popover || s.modal) {
                    s.ctx = null;
                    s.popover = null;
                    s.modal = null;
                    this.render();
                    return;
                }
            }
            if (e.key !== "Enter") return;
            if (e.target.dataset.tdInput === "title") {
                e.preventDefault();
                this.createTask();
            } else if (e.target.dataset.tdInput === "attach") {
                e.preventDefault();
                this.handleAct("attach-go");
            } else if (e.target.dataset.tdInput === "share") {
                e.preventDefault();
                this.handleAct("share-go");
            } else if (e.target.dataset.tdInput === "newlist") {
                e.preventDefault();
                this.handleAct("newlist-go");
            } else if (e.target.dataset.tdInput === "renamelist") {
                e.preventDefault();
                this.handleAct("renamelist-go");
            }
        },

        handleAct(act, el) {
            const s = this.state;
            switch (act) {
                case "close-modal":
                    s.popover = null;
                    s.modal = null;
                    s.ctx = null;
                    break;
                case "close-detail":
                    s.selectedTaskId = null;
                    break;
                case "search-clear":
                    s.search = "";
                    break;
                case "add-task":
                    this.createTask();
                    return;
                case "new-list":
                    s.modal = { type: "newlist", value: "" };
                    break;
                case "share-list":
                    s.modal = { type: "share", listId: s.listId, value: "", perm: "edit" };
                    break;
                case "share-go": {
                    if (!s.modal || s.modal.type !== "share") return;
                    const v = s.modal.value.trim();
                    if (!v) {
                        this.callbacks?.onMistake?.("Zadej jméno nebo e-mail kolegy, se kterým chceš seznam sdílet.");
                        return;
                    }
                    const listId = s.modal.listId;
                    const perm = s.modal.perm;
                    if (!s.sharedWith[listId]) s.sharedWith[listId] = [];
                    if (!s.sharedWith[listId].some(p => p.name.toLowerCase() === v.toLowerCase())) {
                        s.sharedWith[listId].push({ name: v, perm });
                    }
                    s.modal = null;
                    this.emit({ action: "todo_share_list", listId, value: v, permission: perm });
                    this.callbacks?.onInfo?.(`Seznam byl sdílen s uživatelem ${v}.`);
                    break;
                }
                case "newlist-go": {
                    if (!s.modal || s.modal.type !== "newlist") return;
                    const name = s.modal.value.trim();
                    if (!name) {
                        this.callbacks?.onMistake?.("Seznam potřebuje název.");
                        return;
                    }
                    const taskId = s.modal.taskId || null;
                    const newId = "l" + s.lists.length + (Date.now() % 1000);
                    s.lists.push({ id: newId, name, icon: "list" });
                    s.modal = null;
                    if (taskId) {
                        const t = this.find(taskId);
                        if (t) t.listId = newId;
                    }
                    s.view = "list";
                    s.listId = newId;
                    this.emit({ action: "todo_create_list", value: name, taskId });
                    break;
                }
                case "renamelist-go": {
                    if (!s.modal || s.modal.type !== "renamelist") return;
                    const name = s.modal.value.trim();
                    if (!name) {
                        this.callbacks?.onMistake?.("Zadej nový název seznamu.");
                        return;
                    }
                    const l = this.findList(s.modal.listId);
                    if (l) l.name = name;
                    s.modal = null;
                    this.callbacks?.onInfo?.(`Seznam byl přejmenován na „${name}“.`);
                    break;
                }
                case "attach": {
                    if (!el || !el.dataset.tdTask) return;
                    s.modal = { type: "attach", taskId: el.dataset.tdTask, value: "" };
                    break;
                }
                case "attach-go": {
                    if (!s.modal || s.modal.type !== "attach") return;
                    const fileName = s.modal.value.trim();
                    if (!fileName) {
                        this.callbacks?.onMistake?.("Zadej název souboru, který chceš k úkolu připojit.");
                        return;
                    }
                    const t = this.find(s.modal.taskId);
                    if (t) t.files.push(fileName);
                    s.modal = null;
                    this.emit({ action: "todo_attach_file", value: fileName, taskId: t ? t.id : null });
                    break;
                }
                case "delete-task": {
                    const t = this.find(el.dataset.tdTask);
                    if (!t) return;
                    s.tasks = s.tasks.filter(x => x !== t);
                    s.selectedTaskId = null;
                    this.emit({ action: "todo_delete_task", value: t.title, taskId: t.id });
                    break;
                }
                case "toggle-completed":
                    s.completedOpen = !s.completedOpen;
                    break;
                case "info-more":
                    this.callbacks?.onInfo?.("Další možnosti seznamu jsou v této ukázce pouze náhled.");
                    return;
                case "info-sort":
                case "info-group":
                    this.callbacks?.onInfo?.("Řazení a seskupení jsou v této ukázce pouze náhled.");
                    return;
                default:
                    return;
            }
            this.render();
        },

        applyOption(type, val, taskId) {
            const s = this.state;
            const t = taskId ? this.find(taskId) : null;
            const d = s.draft;
            let action;
            if (type === "due") {
                const iso = { today: this.TODAY, tomorrow: this.TOMORROW, next_week: this.NEXT_MONDAY, custom: this.NEXT_MONDAY }[val];
                if (t) t.due = iso; else d.due = iso;
                action = "todo_set_due_date";
            } else if (type === "reminder") {
                if (t) t.reminder = val; else d.reminder = val;
                action = "todo_set_reminder";
                if (val === "tomorrow_9" && this.mission?.id === "m_todo_1") {
                    if (t) t.due = this.TOMORROW; else d.due = this.TOMORROW;
                    this.emit({ action: "todo_set_reminder", value: val, taskId: taskId || null });
                    this.emit({ action: "todo_set_due_date", value: "tomorrow", taskId: taskId || null });
                    return;
                }
            } else {
                if (t) t.repeat = val; else d.repeat = val;
                action = "todo_set_recurrence";
            }
            this.emit({ action, value: val, taskId: taskId || null });
        },

        ctxAction(key) {
            const s = this.state;
            const c = s.ctx;
            s.ctx = null;
            if (c.kind === "email") {
                if (key === "email-add") {
                    const em = s.emails.find(y => y.id === c.id);
                    if (!em) return;
                    this.addTask(em.subject, "tasks", {});
                    this.emit({ action: "todo_from_teams", source: "email", value: em.subject });
                } else if (key === "email-unflag") {
                    s.emails = s.emails.filter(y => y.id !== c.id);
                }
                return;
            }
            if (c.kind === "list") {
                const l = this.findList(c.id);
                if (!l) return;
                if (key === "list-share") {
                    s.modal = { type: "share", listId: l.id, value: "", perm: "edit" };
                } else if (key === "list-rename") {
                    s.modal = { type: "renamelist", listId: l.id, value: l.name };
                } else if (key === "list-delete" && !l.builtin) {
                    s.lists = s.lists.filter(x => x.id !== l.id);
                    s.tasks = s.tasks.filter(t => t.listId !== l.id);
                    if (s.listId === l.id) {
                        s.listId = "tasks";
                        s.view = "list";
                    }
                    this.callbacks?.onInfo?.(`Seznam „${l.name}“ byl odstraněn.`);
                }
                return;
            }
            const t = this.find(c.id);
            if (!t) return;
            switch (key) {
                case "myday":
                    t.myDay = !t.myDay;
                    this.emit({ action: "todo_add_to_my_day", value: t.myDay, taskId: t.id });
                    break;
                case "important":
                    t.important = !t.important;
                    this.emit({ action: "todo_toggle_important", value: t.important, taskId: t.id });
                    break;
                case "done":
                    t.done = !t.done;
                    this.emit({ action: "todo_complete_task", value: t.done, taskId: t.id });
                    break;
                case "due-today":
                    t.due = this.TODAY;
                    this.emit({ action: "todo_set_due_date", value: "today", taskId: t.id });
                    break;
                case "due-tomorrow":
                    t.due = this.TOMORROW;
                    this.emit({ action: "todo_set_due_date", value: "tomorrow", taskId: t.id });
                    break;
                case "due-clear":
                    t.due = null;
                    this.emit({ action: "todo_set_due_date", value: "none", taskId: t.id });
                    break;
                case "new-list":
                    s.modal = { type: "newlist", value: t.title, taskId: t.id };
                    break;
                case "delete":
                    s.tasks = s.tasks.filter(x => x !== t);
                    if (s.selectedTaskId === t.id) s.selectedTaskId = null;
                    this.emit({ action: "todo_delete_task", value: t.title, taskId: t.id });
                    break;
            }
        },

        moveOrCopy(mode, listId) {
            const s = this.state;
            const c = s.ctx;
            s.ctx = null;
            const t = this.find(c.id);
            if (!t) return;
            if (mode === "move") {
                t.listId = listId;
                this.emit({ action: "todo_move_task", value: listId, taskId: t.id });
            } else {
                this.addTask(t.title, listId, { important: t.important, due: t.due, reminder: t.reminder, repeat: t.repeat });
                this.emit({ action: "todo_copy_task", value: listId, taskId: t.id });
            }
        },

        addTask(title, listId, extra) {
            this.state.tasks.push(Object.assign({
                id: "t" + Date.now() + Math.floor(Math.random() * 1000),
                title,
                listId,
                important: false,
                myDay: false,
                due: null,
                reminder: null,
                repeat: null,
                files: [],
                note: "",
                done: false,
                assignedBy: null
            }, extra));
        },

        createTask() {
            const s = this.state;
            const d = s.draft;
            const title = d.title.trim();
            if (!title) {
                this.callbacks?.onMistake?.("Název úkolu je prázdný. Napiš, co máš udělat.");
                return;
            }
            const listId = s.view === "list" ? s.listId : "tasks";
            this.addTask(title, listId, {
                important: s.view === "important",
                myDay: s.view === "myday",
                due: d.due,
                reminder: d.reminder,
                repeat: d.repeat
            });
            s.draft = { title: "", due: null, reminder: null, repeat: null };
            this.emit({ action: "todo_create_task", value: title, listId });
            this.render();
        }
    };
})();
