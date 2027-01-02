/**
 * ============================================================================
 * MICROSOFT ONENOTE DESKTOP (VERTICAL TABS) - 1:1 INTERACTIVE MODULE (onenote.js)
 * Upgraded UI matching screenshots 150417 - 151354 + full mission & bug fixes
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

window.SandboxModules.onenote = {
    state: null,
    container: null,
    mission: null,
    callbacks: null,
    _docClickHandler: null,
    _docKeyHandler: null,
    _idCounter: 100,

    // ========================================================================
    // UTILITIES
    // ========================================================================
    nextId(prefix) {
        this._idCounter += 1;
        return `${prefix}_${this._idCounter}`;
    },

    escapeHtml(value) {
        return String(value ?? "")
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    },

    safeUrl(raw) {
        const trimmed = String(raw ?? "").trim();
        if (!trimmed) return "";
        if (/^(https?:\/\/|mailto:)/i.test(trimmed)) return trimmed;
        if (/^[\w.-]+\.[a-z]{2,}/i.test(trimmed)) return `https://${trimmed}`;
        return "";
    },

    formatCzechTimestamp(date = new Date()) {
        const days = ["neděle", "pondělí", "úterý", "středa", "čtvrtek", "pátek", "sobota"];
        const months = [
            "ledna", "února", "března", "dubna", "května", "června",
            "července", "srpna", "září", "října", "listopadu", "prosince"
        ];
        const hh = String(date.getHours()).padStart(2, "0");
        const mm = String(date.getMinutes()).padStart(2, "0");
        return {
            dateStr: `${days[date.getDay()]} ${date.getDate()}. ${months[date.getMonth()]} ${date.getFullYear()}`,
            timeStr: `${hh}:${mm}`,
            shortStr: `${String(date.getDate()).padStart(2, "0")}.${String(date.getMonth() + 1).padStart(2, "0")}.${date.getFullYear()} ${hh}:${mm}`
        };
    },

    emitAction(action, extra = {}) {
        this.callbacks?.onAction?.({ action, completed: true, ...extra });
    },

    emitInfo(text) {
        this.callbacks?.onInfo?.(text);
    },

    emitMistake(text) {
        this.callbacks?.onMistake?.(text);
    },

    /**
     * Cross-mission fix for m_onenote_9 (teams_integration) vs m_onenote_10 (teams_channel_pin)
     */
    emitTeamsAction(defaultAction) {
        const target = this.mission?.targetCondition?.action;
        if (target === "teams_channel_pin" || target === "teams_integration") {
            this.emitAction(target);
            return target;
        }
        this.emitAction(defaultAction);
        return defaultAction;
    },

    // ========================================================================
    // SVG ICONS (Fluent / Office Monochrome & Accent)
    // ========================================================================
    svg(name, size = 16, color = "currentColor") {
        const s = size;
        const icons = {
            onenoteLogo: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none">
                <rect x="6" y="2" width="16" height="20" rx="2" fill="#9E3BD1"/>
                <rect x="6" y="2" width="16" height="6" rx="1" fill="#C47CE8"/>
                <rect x="6" y="16" width="16" height="6" rx="1" fill="#5E1288"/>
                <rect x="2" y="5.5" width="12" height="13" rx="2" fill="#7719AA"/>
                <path d="M5.4 15.2V8.8h1.5l2.7 4.2V8.8H11v6.4H9.6l-2.8-4.3v4.3H5.4z" fill="#fff"/>
            </svg>`,
            notebook: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none">
                <rect x="3" y="2" width="14" height="16" rx="2" fill="#0F4C81"/>
                <rect x="6" y="2" width="2" height="16" fill="#2A74B8"/>
                <rect x="10" y="6" width="4" height="1.5" rx="0.7" fill="#fff" opacity="0.9"/>
                <rect x="10" y="9.2" width="4" height="1.5" rx="0.7" fill="#fff" opacity="0.7"/>
            </svg>`,
            back: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M16 10H4M9 5l-5 5 5 5"/></svg>`,
            undo: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M4 9h9a4 4 0 0 1 0 8h-3"/><path d="M7 6L4 9l3 3"/></svg>`,
            redo: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M16 9H7a4 4 0 0 0 0 8h3"/><path d="M13 6l3 3-3 3"/></svg>`,
            chevronDown: `<svg width="${s}" height="${s}" viewBox="0 0 16 16" fill="none" stroke="${color}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M4 6l4 4 4-4"/></svg>`,
            chevronUp: `<svg width="${s}" height="${s}" viewBox="0 0 16 16" fill="none" stroke="${color}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M4 10l4-4 4 4"/></svg>`,
            search: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.7" stroke-linecap="round"><circle cx="9" cy="9" r="5.5"/><path d="M13.2 13.2L17 17"/></svg>`,
            menu: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round"><path d="M3 5h14M3 10h14M3 15h14"/></svg>`,
            plus: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.8" stroke-linecap="round"><path d="M10 4v12M4 10h12"/></svg>`,
            addPage: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.4" stroke-linejoin="round"><rect x="4" y="2.5" width="12" height="15" rx="1.5"/><path d="M7.5 8h5M7.5 11.5h5M7.5 14.5h3" stroke-linecap="round"/></svg>`,
            sort: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.5" stroke-linecap="round"><path d="M6 4v12M3.5 13.5L6 16l2.5-2.5"/><path d="M11 6h6M11 10h5M11 14h3"/></svg>`,
            expand: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3h5v5M17 3l-6 6M8 17H3v-5M3 17l6-6"/></svg>`,
            shrink: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M17 8h-5V3M12 8l5-5M3 12h5v5M8 12l-5 5"/></svg>`,
            sticky: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none"><rect x="3" y="3" width="14" height="14" rx="2" fill="#FFE66D" stroke="#8A6D00" stroke-width="1"/><path d="M6 8h8M6 11h6" stroke="#6B5300" stroke-width="1.2" stroke-linecap="round"/></svg>`,
            share: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M4 11v5a1 1 0 0 0 1 1h10a1 1 0 0 0 1-1v-5"/><path d="M10 12V3M6.5 6.5L10 3l3.5 3.5"/></svg>`,
            people: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none" stroke="${color}" stroke-width="1.5" stroke-linecap="round"><circle cx="8" cy="7" r="3"/><path d="M2.5 16c0-2.5 2.4-4 5.5-4s5.5 1.5 5.5 4"/><path d="M14.5 5.5a2.5 2.5 0 0 1 0 5M15.5 12.2c1.5.5 2.5 1.6 2.5 3.3"/></svg>`,
            paste: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="5" y="4" width="14" height="17" rx="2" fill="#FFE69B" stroke="#9B6B16" stroke-width="1.3"/><rect x="8.5" y="2" width="7" height="4" rx="1" fill="#C9A25B" stroke="#8A631B" stroke-width="1"/><path d="M9 11h6M9 14.5h6M9 18h4" stroke="#78581F" stroke-width="1.3" stroke-linecap="round"/></svg>`,
            todoCircle: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="9.5" fill="#7719AA"/><path d="M7.8 12.2l2.9 2.9 5.5-5.8" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
            starTag: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><path d="M12 2.5l2.8 5.7 6.3.9-4.5 4.4 1.1 6.2L12 16.8l-5.7 3 1.1-6.2-4.5-4.4 6.3-.9z" fill="#FFB900" stroke="#B87E00" stroke-width="1"/></svg>`,
            outlookFlag: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><path d="M6 3v18" stroke="#605E5C" stroke-width="1.7" stroke-linecap="round"/><path d="M6 4h11l-2.5 4.5L17 13H6z" fill="#D13438"/></svg>`,
            findTags: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="4" width="12" height="14" rx="1.5" stroke="#484644" stroke-width="1.4"/><path d="M6 8h6M6 11h4M6 14h3" stroke="#484644" stroke-width="1.3" stroke-linecap="round"/><circle cx="16.5" cy="15.5" r="3.5" fill="#fff" stroke="#0078D4" stroke-width="1.5"/><path d="M19.2 18.2l2.3 2.3" stroke="#0078D4" stroke-width="1.6" stroke-linecap="round"/></svg>`,
            mail: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="5" width="18" height="14" rx="2" stroke="#323130" stroke-width="1.4" fill="#F3F7FC"/><path d="M3.5 6l8.5 6.8L20.5 6" stroke="#0078D4" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
            calendar: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="5" width="18" height="16" rx="2" stroke="#484644" stroke-width="1.4" fill="#fff"/><path d="M3 9.5h18" stroke="#484644" stroke-width="1.3"/><path d="M8 3v3M16 3v3" stroke="#484644" stroke-width="1.6" stroke-linecap="round"/><rect x="7" y="13" width="3" height="3" fill="#0078D4"/><rect x="12" y="13" width="3" height="3" fill="#7719AA"/></svg>`,
            teams: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="5" y="6" width="14" height="13" rx="2" fill="#464EB8"/><circle cx="17.5" cy="6.5" r="2.3" fill="#7B83EB"/><path d="M9.5 10h5M12 10v6" stroke="#fff" stroke-width="1.8" stroke-linecap="round"/></svg>`,
            mic: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="9" y="3" width="6" height="11" rx="3" fill="#0078D4"/><path d="M5.5 11.5a6.5 6.5 0 0 0 13 0M12 18v3M8.5 21h7" stroke="#323130" stroke-width="1.5" stroke-linecap="round"/></svg>`,
            table: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="4" width="18" height="16" rx="1.5" stroke="#323130" stroke-width="1.4"/><path d="M3 9h18M3 14h18M9 9v11M15 9v11" stroke="#323130" stroke-width="1.2"/></svg>`,
            printout: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><path d="M6 3h9l4 4v14H6z" fill="#fff" stroke="#323130" stroke-width="1.4"/><path d="M14 3v5h5" stroke="#323130" stroke-width="1.3"/><path d="M9 12h7M9 15h7M9 18h4" stroke="#7719AA" stroke-width="1.3" stroke-linecap="round"/></svg>`,
            paperclip: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="#484644" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M16.5 6.5l-7.8 7.8a2.5 2.5 0 1 0 3.5 3.5l7.8-7.8a4.5 4.5 0 0 0-6.4-6.4L5.8 11.4a6.5 6.5 0 0 0 9.2 9.2l6-6"/></svg>`,
            excel: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="7" y="4" width="14" height="16" rx="1.5" fill="#E6F4EA" stroke="#107C41" stroke-width="1.3"/><path d="M13 4v16M7 10h14M7 15h14" stroke="#107C41" stroke-width="1.1"/><rect x="3" y="7" width="10" height="10" rx="1.5" fill="#107C41"/><path d="M6 10l4 4M10 10l-4 4" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/></svg>`,
            picture: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="5" width="18" height="14" rx="2" fill="#E8F4FD" stroke="#0078D4" stroke-width="1.3"/><circle cx="8.5" cy="9.5" r="1.8" fill="#FFB900"/><path d="M3.5 16.5l5-4.5 4 3.5 3-2.5 5 3.5" fill="#5CB85C" stroke="#2D7D46" stroke-width="1" stroke-linejoin="round"/></svg>`,
            link: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="#323130" stroke-width="1.7" stroke-linecap="round"><path d="M10 13a4.5 4.5 0 0 0 6.4.4l2.2-2.2a4.5 4.5 0 0 0-6.4-6.4L10.8 6"/><path d="M14 11a4.5 4.5 0 0 0-6.4-.4l-2.2 2.2a4.5 4.5 0 0 0 6.4 6.4L13.2 18"/></svg>`,
            loop: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><path d="M6 14a6 6 0 1 1 6 6H6v-6z" stroke="#7719AA" stroke-width="2" fill="#F3E8F8"/></svg>`,
            lock: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="5" y="10" width="14" height="11" rx="2" fill="#FFE69B" stroke="#7A5A00" stroke-width="1.4"/><path d="M8 10V7.5a4 4 0 0 1 8 0V10" stroke="#7A5A00" stroke-width="1.6" stroke-linecap="round"/></svg>`,
            sync: `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none"><circle cx="14" cy="14" r="11" stroke="#107C10" stroke-width="1.8"/><path d="M9.5 13a4.5 4.5 0 0 1 7.6-2.5L19 12.5M18.5 15a4.5 4.5 0 0 1-7.6 2.5L9 15.5" stroke="#107C10" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
            folder: `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none"><path d="M3 7a2 2 0 0 1 2-2h6l2.5 3H23a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" stroke="#323130" stroke-width="1.5" fill="#fff"/></svg>`,
            copilot: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none"><circle cx="10" cy="10" r="7.5" stroke="#7719AA" stroke-width="1.5" fill="#F3E8F8"/><path d="M10 5l1.2 3.3L14.5 9.5l-3.3 1.2L10 14l-1.2-3.3L5.5 9.5l3.3-1.2L10 5z" fill="#7719AA"/></svg>`,
            moon: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="#323130" stroke-width="1.6" stroke-linejoin="round"><path d="M19 14.5A7.5 7.5 0 0 1 9.5 5a7.5 7.5 0 1 0 9.5 9.5z"/></svg>`,
            ruler: `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none"><rect x="3" y="8" width="18" height="8" rx="1.5" transform="rotate(-18 12 12)" fill="#F3F2F1" stroke="#323130" stroke-width="1.4"/><path d="M7 11l1 2.5M11 9.7l1 2.5M15 8.4l1 2.5" stroke="#323130" stroke-width="1.2" stroke-linecap="round"/></svg>`,
            quickNote: `<svg width="${s}" height="${s}" viewBox="0 0 20 20" fill="none"><rect x="4" y="2.5" width="12" height="15" rx="1.5" stroke="#323130" stroke-width="1.4"/><path d="M7 7h6M7 10.5h6M7 14h3.5" stroke="#605E5C" stroke-width="1.2" stroke-linecap="round"/></svg>`
        };
        return icons[name] || "";
    },

    buildDemoDiagramSvg(label = "Ukázka kódu / poznámky") {
        const safe = this.escapeHtml(label);
        return `<svg viewBox="0 0 380 185" xmlns="http://www.w3.org/2000/svg" style="width:100%;height:auto;display:block;background:#f8fafd;">
            <rect x="0" y="0" width="380" height="24" fill="#e9eff8"/>
            <circle cx="14" cy="12" r="4" fill="#e06c75"/>
            <circle cx="28" cy="12" r="4" fill="#e5c07b"/>
            <circle cx="42" cy="12" r="4" fill="#98c379"/>
            <text x="58" y="16" font-family="Segoe UI, sans-serif" font-size="10.5" fill="#4b5563">${safe}</text>
            <text x="16" y="48" font-family="Consolas, monospace" font-size="11" fill="#005cc5">import</text>
            <text x="64" y="48" font-family="Consolas, monospace" font-size="11" fill="#24292e">projekt_analyza</text>
            <text x="16" y="66" font-family="Consolas, monospace" font-size="11" fill="#6a737d"># Přehled úkolů a milníků týmu</text>
            <text x="16" y="88" font-family="Consolas, monospace" font-size="11" fill="#d73a49">def</text>
            <text x="44" y="88" font-family="Consolas, monospace" font-size="11" fill="#6f42c1">stav_projektu</text>
            <text x="135" y="88" font-family="Consolas, monospace" font-size="11" fill="#24292e">(nazev, hotovo):</text>
            <text x="32" y="108" font-family="Consolas, monospace" font-size="11" fill="#24292e">print(</text>
            <text x="74" y="108" font-family="Consolas, monospace" font-size="11" fill="#032f62">"Projekt Testovací firma:"</text>
            <text x="256" y="108" font-family="Consolas, monospace" font-size="11" fill="#24292e">, hotovo)</text>
            <rect x="16" y="128" width="348" height="40" rx="6" fill="#eef4fc" stroke="#c5d8f1"/>
            <text x="28" y="146" font-family="Segoe UI, sans-serif" font-size="11" font-weight="600" fill="#1f4e79">Firma Příklad • Synchronizace OneNote aktivní</text>
            <text x="28" y="161" font-family="Segoe UI, sans-serif" font-size="10.5" fill="#4b5563">Klikni pravým tlačítkem na obrázek pro OCR, oříznutí nebo otočení.</text>
        </svg>`;
    },

    // ========================================================================
    // INITIALIZATION & LIFECYCLE
    // ========================================================================
    init(container, mission, callbacks) {
        this.destroy();
        this.container = container;
        this.mission = mission || null;
        this.callbacks = callbacks || {};

        const ts = this.formatCzechTimestamp(new Date(2026, 9, 20, 15, 3));
        const imgId = this.nextId("img");

        const sections = [
            {
                id: "sec_quick",
                name: "Rychlé poznámky",
                color: "#0078d4",
                passwordProtected: false,
                locked: false,
                password: "",
                pages: [
                    {
                        id: "pg_q1",
                        title: "Nepojmenovaná stránka",
                        content: `<p>Rychlý zápis z pracovního dne v aplikaci OneNote.</p>
                                  <div class="no-image-frame" data-no-img-id="${imgId}" data-rotation="0" data-alt="Ukázka výřezu obrazovky">
                                      <div class="no-image-preview">${this.buildDemoDiagramSvg("ukazka_projekt.py")}</div>
                                      <span class="no-img-handle tl"></span><span class="no-img-handle tc"></span><span class="no-img-handle tr"></span>
                                      <span class="no-img-handle ml"></span><span class="no-img-handle mr"></span>
                                      <span class="no-img-handle bl"></span><span class="no-img-handle bc"></span><span class="no-img-handle br"></span>
                                  </div>`,
                        createdAt: `${ts.dateStr}   15:03`,
                        updatedAt: Date.now() - 400000,
                        isSubpage: false,
                        unread: false,
                        inkPaths: []
                    },
                    {
                        id: "pg_q2",
                        title: "Vytvořený výřez obrazovky",
                        content: `<p>Záloha poznámky pořízené pomocí nástroje Výřez obrazovky.</p>`,
                        createdAt: "čtvrtek 15. října 2026   11:06",
                        updatedAt: Date.now() - 900000,
                        isSubpage: true,
                        unread: false,
                        inkPaths: []
                    }
                ]
            },
            {
                id: "sec_1",
                name: "Nový oddíl 1",
                color: "#107c10",
                passwordProtected: false,
                locked: false,
                password: "",
                pages: [
                    {
                        id: "pg_s1_1",
                        title: "Poznámky z úvodní schůzky",
                        content: `<p>Shrnutí požadavků klienta <strong>Firma Příklad</strong>.</p>
                                  <div class="no-task-row"><input type="checkbox" class="no-task-checkbox"><span class="no-task-text">Připravit harmonogram migrace do cloudu</span></div>
                                  <div class="no-task-row"><input type="checkbox" class="no-task-checkbox"><span class="no-task-text">Ověřit oprávnění v Microsoft Teams</span></div>`,
                        createdAt: "pondělí 19. října 2026   09:15",
                        updatedAt: Date.now() - 600000,
                        isSubpage: false,
                        unread: false,
                        inkPaths: []
                    }
                ]
            },
            {
                id: "sec_2",
                name: "Nový oddíl 2",
                color: "#d83b01",
                passwordProtected: false,
                locked: false,
                password: "",
                pages: [
                    {
                        id: "pg_s2_1",
                        title: "Nápady a odkazy",
                        content: `<p>Užitečné podklady pro tým Jany Testovací:</p>
                                  <p><a href="https://www.example.com/prirucka" target="_blank" rel="noopener noreferrer">Interní příručka M365</a></p>`,
                        createdAt: "pátek 16. října 2026   14:22",
                        updatedAt: Date.now() - 1200000,
                        isSubpage: false,
                        unread: true,
                        inkPaths: []
                    }
                ]
            },
            {
                id: "sec_3",
                name: "Nový oddíl 3",
                color: "#107c10",
                passwordProtected: false,
                locked: false,
                password: "",
                pages: [
                    {
                        id: "pg_s3_1",
                        title: "Nepojmenovaná stránka",
                        content: `<p>Sem napište své poznámky, vložte soubor nebo vytvořte zaškrtávací seznam úkolů (Ctrl+1).</p>
                                  <p style="color:#605e5c; margin-top:8px;"><em>Tip: Klikněte pravým tlačítkem myši na oddíl, stránku nebo plátno pro zobrazení kontextového menu.</em></p>`,
                        createdAt: `${ts.dateStr}   ${ts.timeStr}`,
                        updatedAt: Date.now() - 100000,
                        isSubpage: false,
                        unread: false,
                        inkPaths: []
                    },
                    {
                        id: "pg_s3_2",
                        title: "OneNote0-Základní Zápisky, stránky a sekce",
                        content: `<table style="border-collapse:collapse;">
                            <tr><td>OneNote</td><td>0-Základní</td><td>Zápisky, stránky a sekce - vytvoření a evidence poznámek</td></tr>
                            <tr><td>OneNote</td><td>0-Základní</td><td>Přidávání textu, obrázků a odkazů - jejich formátování</td></tr>
                            <tr><td>OneNote</td><td>0-Základní</td><td>Vyhledávání poznámek</td></tr>
                            <tr><td>OneNote</td><td>1-Pokročilý</td><td>Struktura bloků</td></tr>
                            <tr><td>OneNote</td><td>1-Pokročilý</td><td>Organizace úkolů</td></tr>
                            <tr><td>OneNote</td><td>1-Pokročilý</td><td>Vkládání souborů</td></tr>
                            <tr><td>OneNote</td><td>2-Specialista</td><td>Sdílení poznámkového bloku</td></tr>
                            <tr><td>OneNote</td><td>2-Specialista</td><td>Šablony meetingů</td></tr>
                            <tr><td>OneNote</td><td>2-Specialista</td><td>Propojení s Outlookem</td></tr>
                            <tr><td>OneNote</td><td>2-Specialista</td><td>Propojení s Teams</td></tr>
                        </table>`,
                        createdAt: `${ts.dateStr}   15:03`,
                        updatedAt: Date.now() - 200000,
                        isSubpage: false,
                        unread: false,
                        inkPaths: []
                    }
                ]
            }
        ];

        this.state = {
            activeRibbonTab: "home",
            ribbonExpanded: true,
            activeNotebook: "Projekt Testovací firma",
            notebookExpanded: true,
            leftPaneCollapsed: false,
            pagesPaneWidth: 200,
            fullPageMode: false,
            sections,
            activeSectionId: "sec_3",
            activePageId: "pg_s3_1",
            sortMode: "none", // none | alpha | created | updated
            hidePageTitle: false,

            // Search (top-right canvas box + titlebar search)
            searchScope: "Tento poznámkový blok", // DEFAULT per spec!
            searchQuery: "",
            searchScopeOpen: false,
            searchResultsOpen: false,
            titleSearchQuery: "",
            titleSearchOpen: false,

            // Backstage
            backstageOpen: false,
            backstageTab: "info", // info | new | open | save | print | share | export | send | account | options
            bsSettingsOpen: false,

            // Canvas appearance & tools
            darkCanvas: false,
            pageColor: "#ffffff",
            ruleStyle: "none", // none | lines | grid
            zoom: 100,
            activePen: null, // null | { color, width, highlighter }
            rulerVisible: false,
            selectedImageId: null,
            authorsHidden: false,
            hidePageNumbers: false,

            // Floating popovers / menus
            popover: null, // { type, x, y }
            ctxMenu: { open: false, x: 0, y: 0, type: null, targetId: null, targetIndex: -1, submenu: null },
            modal: null, // { type, data }

            // Sticky Notes side panel
            stickyOpen: false,
            stickyNotes: [
                { id: "st_1", color: "#fff4a3", text: "Zkontrolovat poznámky z porady před odesláním." },
                { id: "st_2", color: "#d7f0d2", text: "Připomenout týmu sdílený blok v Teams." }
            ],

            // Clipboard & history
            clipboardPage: null,
            clipboardText: "",
            undoStack: [],
            historyBackStack: []
        };

        this.bindGlobalListeners();
        this.render();
    },

    destroy() {
        if (this._docClickHandler) {
            document.removeEventListener("click", this._docClickHandler);
            this._docClickHandler = null;
        }
        if (this._docKeyHandler) {
            document.removeEventListener("keydown", this._docKeyHandler);
            this._docKeyHandler = null;
        }
        this._isDrawing = false;
        this._activeStroke = null;
    },

    bindGlobalListeners() {
        this._docClickHandler = (e) => {
            if (!this.container || !this.state) return;
            const s = this.state;
            let changed = false;

            if (s.ctxMenu.open && !e.target.closest(".no-ctx-portal")) {
                s.ctxMenu.open = false;
                s.ctxMenu.submenu = null;
                changed = true;
            }
            if (s.popover && !e.target.closest(".no-popover") && !e.target.closest("[data-no-popover-trigger]")) {
                s.popover = null;
                changed = true;
            }
            if (s.searchScopeOpen && !e.target.closest(".no-canvas-search-wrap")) {
                s.searchScopeOpen = false;
                changed = true;
            }
            if (s.searchResultsOpen && !e.target.closest(".no-canvas-search-wrap")) {
                s.searchResultsOpen = false;
                changed = true;
            }
            if (s.titleSearchOpen && !e.target.closest(".no-titlebar-search-wrap")) {
                s.titleSearchOpen = false;
                changed = true;
            }
            if (s.bsSettingsOpen && !e.target.closest("#no-bs-settings-wrap")) {
                s.bsSettingsOpen = false;
                changed = true;
            }
            if (changed) this.render();
        };

        this._docKeyHandler = (e) => {
            if (!this.container || !this.state || !this.container.querySelector("#no-root")) return;
            const s = this.state;
            const isTypingInModal = e.target.closest?.(".no-modal");

            if (e.key === "Escape") {
                if (s.modal || s.ctxMenu.open || s.popover || s.searchScopeOpen || s.searchResultsOpen || s.titleSearchOpen || s.bsSettingsOpen) {
                    s.modal = null;
                    s.ctxMenu.open = false;
                    s.popover = null;
                    s.searchScopeOpen = false;
                    s.searchResultsOpen = false;
                    s.titleSearchOpen = false;
                    s.bsSettingsOpen = false;
                    this.render();
                } else if (s.backstageOpen) {
                    s.backstageOpen = false;
                    this.render();
                }
                return;
            }

            if (isTypingInModal) return;

            if (e.ctrlKey && e.key === "1") {
                e.preventDefault();
                this.insertTaskRow();
                this.emitAction("organize_tasks");
                this.emitInfo("Zaškrtávací úkol (Ctrl+1) byl vložen na stránku.");
            } else if (e.ctrlKey && (e.key === "k" || e.key === "K")) {
                e.preventDefault();
                this.openLinkModal();
            } else if (e.ctrlKey && (e.key === "n" || e.key === "N")) {
                e.preventDefault();
                this.createPage();
            } else if (e.ctrlKey && (e.key === "f" || e.key === "F")) {
                e.preventDefault();
                s.searchScope = "Najít na této stránce (Ctrl+F)";
                this.render();
                this.container.querySelector("#no-canvas-search-input")?.focus();
            } else if (e.ctrlKey && (e.key === "q" || e.key === "Q")) {
                e.preventDefault();
                const pg = this.getActivePage();
                if (pg) {
                    pg.unread = !pg.unread;
                    this.render();
                }
            }
        };

        document.addEventListener("click", this._docClickHandler);
        document.addEventListener("keydown", this._docKeyHandler);
    },

    // ========================================================================
    // STATE HELPERS
    // ========================================================================
    getActiveSection() {
        return this.state.sections.find(sec => sec.id === this.state.activeSectionId) || this.state.sections[0];
    },

    getSectionById(id) {
        return this.state.sections.find(sec => sec.id === id) || null;
    },

    getActivePage() {
        const sec = this.getActiveSection();
        if (!sec) return null;
        return sec.pages.find(pg => pg.id === this.state.activePageId) || sec.pages[0] || null;
    },

    getPageById(section, pageId) {
        return section?.pages?.find(pg => pg.id === pageId) || null;
    },

    getSortedPages(section) {
        const list = [...(section?.pages || [])];
        if (this.state.sortMode === "alpha") {
            list.sort((a, b) => a.title.localeCompare(b.title, "cs"));
        } else if (this.state.sortMode === "created") {
            list.sort((a, b) => a.id.localeCompare(b.id));
        } else if (this.state.sortMode === "updated") {
            list.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
        }
        return list;
    },

    snapshotUndo() {
        const pg = this.getActivePage();
        if (!pg) return;
        this.state.undoStack.push({ pageId: pg.id, content: pg.content, title: pg.title });
        if (this.state.undoStack.length > 20) this.state.undoStack.shift();
    },

    syncCanvasFromDom() {
        const pg = this.getActivePage();
        if (!pg) return;
        const titleEl = this.container?.querySelector("#no-canvas-title");
        const bodyEl = this.container?.querySelector("#no-canvas-body");
        if (titleEl) {
            pg.title = titleEl.textContent || "";
        }
        if (bodyEl) {
            // Persist checkbox states as HTML attribute before capturing innerHTML
            bodyEl.querySelectorAll('input[type="checkbox"]').forEach(cb => {
                if (cb.checked) cb.setAttribute("checked", "checked");
                else cb.removeAttribute("checked");
            });
            pg.content = bodyEl.innerHTML;
        }
    },

    // ========================================================================
    // DOMAIN MUTATIONS
    // ========================================================================
    createSection(name) {
        const palette = ["#0078d4", "#107c10", "#d83b01", "#7719aa", "#038387", "#c239b3", "#ca5010"];
        const secNum = this.state.sections.length;
        const secName = name || `Nový oddíl ${secNum}`;
        const secId = this.nextId("sec");
        const pgId = this.nextId("pg");
        const ts = this.formatCzechTimestamp();
        const newSec = {
            id: secId,
            name: secName,
            color: palette[secNum % palette.length],
            passwordProtected: false,
            locked: false,
            password: "",
            pages: [{
                id: pgId,
                title: "Nepojmenovaná stránka",
                content: `<p></p>`,
                createdAt: `${ts.dateStr}   ${ts.timeStr}`,
                updatedAt: Date.now(),
                isSubpage: false,
                unread: false,
                inkPaths: []
            }]
        };
        this.state.sections.push(newSec);
        this.state.activeSectionId = secId;
        this.state.activePageId = pgId;
        this.state.selectedImageId = null;
        this.render();
        this.emitAction("create_section_page");
        this.emitInfo(`Oddíl „${secName}“ byl vytvořen.`);
    },

    createPage(title = "Nepojmenovaná stránka", afterIndex = -1) {
        const sec = this.getActiveSection();
        if (!sec) return;
        this.syncCanvasFromDom();
        const pgId = this.nextId("pg");
        const ts = this.formatCzechTimestamp();
        const count = sec.pages.length + 1;
        const finalTitle = title === "Nepojmenovaná stránka" && sec.pages.some(p => p.title === "Nepojmenovaná stránka")
            ? `Nová stránka ${count}`
            : title;
        const newPg = {
            id: pgId,
            title: finalTitle,
            content: `<p></p>`,
            createdAt: `${ts.dateStr}   ${ts.timeStr}`,
            updatedAt: Date.now(),
            isSubpage: false,
            unread: false,
            inkPaths: []
        };
        if (afterIndex >= 0 && afterIndex < sec.pages.length) {
            sec.pages.splice(afterIndex + 1, 0, newPg);
        } else {
            sec.pages.push(newPg);
        }
        this.state.activePageId = pgId;
        this.state.selectedImageId = null;
        this.render();
        this.emitAction("create_section_page");
        this.emitInfo(`Stránka „${finalTitle}“ byla přidána.`);
    },

    appendToCanvas(htmlFragment) {
        const pg = this.getActivePage();
        if (!pg) return;
        this.syncCanvasFromDom();
        this.snapshotUndo();
        pg.content = `${pg.content || ""}${htmlFragment}`;
        pg.updatedAt = Date.now();
        this.render();
    },

    insertTaskRow(text = "Nový úkol ke splnění") {
        this.appendToCanvas(
            `<div class="no-task-row"><input type="checkbox" class="no-task-checkbox"><span class="no-task-text">${this.escapeHtml(text)}</span></div>`
        );
    },

    insertPrintout(filename = "Specifikace_projektu.pdf") {
        this.appendToCanvas(
            `<div class="no-printout-card" contenteditable="false">
                <div class="no-printout-head">
                    <span>📄 Výtisk souboru: ${this.escapeHtml(filename)}</span>
                    <span style="color:#605e5c;font-weight:400;">Strana 1 / 1</span>
                </div>
                <div class="no-printout-page">
                    <div style="font-weight:700;font-size:13px;color:#5f1288;margin-bottom:6px;">Projektová dokumentace – Firma Příklad</div>
                    <div style="color:#323130;margin-bottom:6px;">Shrnutí hlavních cílů, milníků a odpovědností projektového týmu pro rok 2026.</div>
                    <div style="border-top:1px solid #e1dfdd;padding-top:6px;color:#605e5c;font-size:11px;">• Analýza požadavků &nbsp;• Pilotní provoz v Teams &nbsp;• Zaškolení uživatelů</div>
                </div>
            </div><p></p>`
        );
        this.emitAction("insert_files");
        this.emitInfo(`Výtisk souboru „${filename}“ byl vložen na stránku.`);
    },

    insertAttachment(filename = "Rozpocet_projektu.xlsx") {
        this.appendToCanvas(
            `<div class="no-attach-chip" contenteditable="false">
                ${this.svg("paperclip", 15, "#7719aa")}
                <span><strong>${this.escapeHtml(filename)}</strong> <span style="color:#605e5c;">(příloha • 248 KB)</span></span>
            </div><p></p>`
        );
        this.emitAction("insert_files");
        this.emitInfo(`Soubor „${filename}“ byl přiložen jako příloha.`);
    },

    insertImageFrame(label = "Vložený obrázek") {
        const imgId = this.nextId("img");
        this.appendToCanvas(
            `<div class="no-image-frame selected" data-no-img-id="${imgId}" data-rotation="0" data-alt="${this.escapeHtml(label)}" contenteditable="false">
                <div class="no-image-preview">${this.buildDemoDiagramSvg(label)}</div>
                <span class="no-img-handle tl"></span><span class="no-img-handle tc"></span><span class="no-img-handle tr"></span>
                <span class="no-img-handle ml"></span><span class="no-img-handle mr"></span>
                <span class="no-img-handle bl"></span><span class="no-img-handle bc"></span><span class="no-img-handle br"></span>
            </div><p></p>`
        );
        this.state.selectedImageId = imgId;
        this.state.activeRibbonTab = "pictureFormat";
        this.render();
    },

    insertMeetingTemplate(meeting) {
        const m = meeting || {
            title: "Týdenní porada projektu",
            date: "úterý 20. října 2026, 14:00–15:00",
            location: "Microsoft Teams – Projekty",
            attendees: ["Jana Testovací", "Petr Novák", "Eva Dvořáková"]
        };
        const attendeesHtml = m.attendees.map(a =>
            `<div class="no-task-row"><input type="checkbox" class="no-task-checkbox"><span class="no-task-text">${this.escapeHtml(a)}</span></div>`
        ).join("");
        this.appendToCanvas(
            `<div class="no-meeting-card">
                <h4>📅 ${this.escapeHtml(m.title)}</h4>
                <div class="no-meeting-meta"><strong>Datum a čas:</strong> ${this.escapeHtml(m.date)} &nbsp;|&nbsp; <strong>Místo:</strong> ${this.escapeHtml(m.location)}</div>
                <div style="font-weight:600;margin-bottom:3px;">Účastníci:</div>
                ${attendeesHtml}
                <div style="font-weight:600;margin:8px 0 3px;">Program jednání:</div>
                <ul style="margin:0;padding-left:20px;">
                    <li>Vyhodnocení předchozích úkolů</li>
                    <li>Aktuální stav dodávek a rizika</li>
                    <li>Další kroky a termíny</li>
                </ul>
            </div><p></p>`
        );
        this.emitAction("meeting_templates");
        this.emitInfo(`Šablona schůzky „${m.title}“ byla vložena do stránky.`);
    },

    insertTable(rows = 2, cols = 2) {
        const trHtml = Array.from({ length: rows }, (_, r) =>
            `<tr>${Array.from({ length: cols }, (_, c) =>
                r === 0 ? `<th>Sloupec ${c + 1}</th>` : `<td>&nbsp;</td>`
            ).join("")}</tr>`
        ).join("");
        this.appendToCanvas(`<table>${trHtml}</table><p></p>`);
        this.emitInfo(`Tabulka ${rows}×${cols} byla vložena na stránku.`);
    },

    applyFormatCommand(cmd, value = null) {
        const bodyEl = this.container?.querySelector("#no-canvas-body");
        if (!bodyEl) return;
        this.snapshotUndo();
        bodyEl.focus();
        try {
            document.execCommand(cmd, false, value);
        } catch (_err) {
            // Ignore unsupported command errors in sandboxed browsers
        }
        this.syncCanvasFromDom();
    },

    openLinkModal() {
        this.syncCanvasFromDom();
        this.state.modal = {
            type: "link",
            data: { text: "Dokumentace projektu", url: "https://www.example.com/dokumentace" }
        };
        this.render();
    },

    openShareModal() {
        this.state.modal = {
            type: "share",
            data: { email: "", permission: "Může upravovat", message: "" }
        };
        this.render();
    },

    openPasswordModal(sectionId) {
        const sec = this.getSectionById(sectionId) || this.getActiveSection();
        if (!sec) return;
        this.state.modal = {
            type: "password",
            data: { sectionId: sec.id, sectionName: sec.name, mode: sec.passwordProtected ? "remove" : "set" }
        };
        this.render();
    },

    openRenameModal(kind, id, currentName) {
        this.state.modal = {
            type: "rename",
            data: { kind, id, name: currentName || "" }
        };
        this.render();
    },

    openPopover(type, anchorEl) {
        const appRect = this.container.querySelector("#no-root")?.getBoundingClientRect();
        const rect = anchorEl?.getBoundingClientRect();
        if (!appRect || !rect) return;
        const left = Math.max(8, Math.min(rect.left - appRect.left, appRect.width - 280));
        const top = Math.max(8, Math.min(rect.bottom - appRect.top + 3, appRect.height - 200));
        this.state.popover = { type, left, top };
        this.render();
    },

    computeSearchResults(query, scope) {
        const q = String(query || "").trim().toLowerCase();
        if (!q) return [];
        const activeSec = this.getActiveSection();
        const activePg = this.getActivePage();
        let targetSections = this.state.sections;

        if (scope === "Najít na této stránce (Ctrl+F)") {
            if (!activePg) return [];
            const hay = `${activePg.title} ${activePg.content.replace(/<[^>]+>/g, " ")}`.toLowerCase();
            return hay.includes(q) ? [{ section: activeSec, page: activePg }] : [];
        }
        if (scope === "Tento oddíl" || scope === "Tato skupina oddílu") {
            targetSections = activeSec ? [activeSec] : [];
        }

        const results = [];
        targetSections.forEach(sec => {
            sec.pages.forEach(pg => {
                const hay = `${pg.title} ${sec.name} ${pg.content.replace(/<[^>]+>/g, " ")}`.toLowerCase();
                if (hay.includes(q)) results.push({ section: sec, page: pg });
            });
        });
        return results;
    },

    // ========================================================================
    // MAIN RENDER
    // ========================================================================
    render() {
        if (!this.container || !this.state) return;
        const s = this.state;
        const activeSec = this.getActiveSection();
        const activePg = this.getActivePage();
        const pages = this.getSortedPages(activeSec);
        const searchResults = s.searchResultsOpen ? this.computeSearchResults(s.searchQuery, s.searchScope) : [];
        const titleResults = s.titleSearchOpen ? this.computeSearchResults(s.titleSearchQuery, "Všechny poznámkové bloky") : [];
        const canvasBg = s.darkCanvas ? "#1e1e1e" : (s.pageColor || "#ffffff");

        this.container.innerHTML = `
            <div class="no-app" id="no-root">
                <!-- 1. PURPLE TITLEBAR (#7719AA) -->
                <header class="no-titlebar">
                    <div class="no-titlebar-left">
                        <span class="no-app-logo" title="Microsoft OneNote">${this.svg("onenoteLogo", 20)}</span>
                        <button class="no-qat-btn" id="no-qat-back" title="Zpět" ${s.historyBackStack.length ? "" : "disabled"}>${this.svg("back", 15, "#fff")}</button>
                        <button class="no-qat-btn" id="no-qat-undo" title="Zpět (Undo)" ${s.undoStack.length ? "" : "disabled"}>${this.svg("undo", 15, "#fff")}</button>
                        <button class="no-qat-btn no-qat-chevron" id="no-qat-more" title="Přizpůsobit panel nástrojů Rychlý přístup">${this.svg("chevronDown", 11, "#fff")}</button>
                        <span class="no-window-title" id="no-window-title">${this.escapeHtml(activePg ? activePg.title : "OneNote")} &nbsp;-&nbsp; OneNote</span>
                    </div>

                    <div class="no-titlebar-search-wrap">
                        <div class="no-titlebar-search">
                            ${this.svg("search", 14, "#4f2a65")}
                            <input type="text" id="no-titlebar-search-input" value="${this.escapeHtml(s.titleSearchQuery)}" placeholder="Hledat" autocomplete="off">
                        </div>
                        ${s.titleSearchOpen && s.titleSearchQuery.trim() ? `
                            <div class="no-titlebar-results">
                                ${titleResults.length ? titleResults.map(r => `
                                    <div class="no-search-res-item" data-no-jump-sec="${r.section.id}" data-no-jump-pg="${r.page.id}">
                                        <span style="font-weight:500;">${this.escapeHtml(r.page.title)}</span>
                                        <span class="no-search-res-sub">${this.escapeHtml(r.section.name)}</span>
                                    </div>
                                `).join("") : `<div style="padding:8px 10px;color:#605e5c;">Žádné výsledky pro „${this.escapeHtml(s.titleSearchQuery)}“.</div>`}
                            </div>
                        ` : ""}
                    </div>

                    <div class="no-titlebar-right">
                        <button class="no-avatar" id="no-avatar-btn" title="Jana Testovací (Firma Příklad)">JT</button>
                        <button class="no-win-btn" data-no-win="min" title="Minimalizovat">—</button>
                        <button class="no-win-btn" data-no-win="max" title="Maximalizovat">☐</button>
                        <button class="no-win-btn close" data-no-win="close" title="Zavřít">✕</button>
                    </div>
                </header>

                <!-- 2. MENU TAB STRIP (#F3F2F1) -->
                <nav class="no-menubar">
                    <div class="no-menubar-tabs">
                        <div class="no-menu-tab" id="no-file-btn">Soubor</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "home" ? "active" : ""}" data-no-rtab="home">Domů</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "insert" ? "active" : ""}" data-no-rtab="insert">Vložení</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "draw" ? "active" : ""}" data-no-rtab="draw">Kreslení</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "history" ? "active" : ""}" data-no-rtab="history">Historie</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "review" ? "active" : ""}" data-no-rtab="review">Revize</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "view" ? "active" : ""}" data-no-rtab="view">Zobrazení</div>
                        <div class="no-menu-tab ${s.activeRibbonTab === "help" ? "active" : ""}" data-no-rtab="help">Nápověda</div>
                        ${s.selectedImageId ? `
                            <div class="no-menu-tab contextual ${s.activeRibbonTab === "pictureFormat" ? "active" : ""}" data-no-rtab="pictureFormat">Formát obrázku</div>
                        ` : ""}
                    </div>
                    <div class="no-menubar-right">
                        <button class="no-sticky-pill ${s.stickyOpen ? "active" : ""}" id="no-btn-sticky" title="Otevřít panel Sticky Notes">
                            ${this.svg("sticky", 13)} Sticky Notes
                        </button>
                        <div class="no-share-wrap">
                            <button class="no-share-pill" id="no-btn-share" data-no-popover-trigger="share">
                                ${this.svg("share", 13, "#fff")} Sdílet ${this.svg("chevronDown", 10, "#fff")}
                            </button>
                        </div>
                        <button class="no-icon-tab-btn" id="no-btn-feedback" title="Zpětná vazba a spolupráce">
                            ${this.svg("people", 15, "#323130")}
                        </button>
                    </div>
                </nav>

                <!-- 3. COLLAPSIBLE FLOATING FLUENT RIBBON CARD -->
                ${s.ribbonExpanded && !s.fullPageMode ? `
                    <div class="no-ribbon-shell">
                        <div class="no-ribbon">
                            ${this.renderRibbon(s.activeRibbonTab)}
                            <button class="no-ribbon-collapse" id="no-ribbon-collapse-btn" title="Sbalit pás karet">
                                ${this.svg("chevronUp", 13, "#605e5c")}
                            </button>
                        </div>
                    </div>
                ` : ""}

                <!-- 4. VERTICAL TABS WORKSPACE -->
                <div class="no-workspace">
                    ${!s.fullPageMode ? `
                        <!-- 4A. Left Notebook & Sections Pane (#EDEFF2) -->
                        <aside class="no-notebook-pane ${s.leftPaneCollapsed ? "collapsed" : ""}">
                            <div class="no-nb-top">
                                <button class="no-hamburger-btn" id="no-hamburger-btn" title="${s.leftPaneCollapsed ? "Rozbalit navigaci" : "Sbalit navigaci"}">
                                    ${this.svg("menu", 16, "#323130")}
                                </button>
                            </div>
                            ${!s.leftPaneCollapsed ? `
                                <div class="no-nb-scroll">
                                    <div class="no-nb-header" id="no-nb-toggle" title="Rozbalit / sbalit poznámkový blok">
                                        <span class="no-nb-chevron ${s.notebookExpanded ? "" : "collapsed"}">${this.svg("chevronDown", 11, "#605e5c")}</span>
                                        ${this.svg("notebook", 16)}
                                        <span style="flex:1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${this.escapeHtml(s.activeNotebook)}</span>
                                    </div>
                                    ${s.notebookExpanded ? `
                                        ${s.sections.map((sec, idx) => `
                                            <div class="no-section-tab ${s.activeSectionId === sec.id ? "active" : ""}"
                                                 data-no-section="${sec.id}"
                                                 data-no-section-index="${idx}"
                                                 title="${this.escapeHtml(sec.name)}">
                                                <div class="no-section-color" style="background:${this.escapeHtml(sec.color)};"></div>
                                                <span class="no-section-name">${this.escapeHtml(sec.name)}</span>
                                                ${sec.passwordProtected ? `<span class="no-section-lock" title="Chráněno heslem">🔒</span>` : ""}
                                            </div>
                                        `).join("")}
                                        <button class="no-add-section-btn" id="no-btn-add-section">
                                            ${this.svg("plus", 14, "#7719aa")} Nový oddíl
                                        </button>
                                    ` : ""}
                                </div>
                                <button class="no-quick-notes-pin" id="no-pin-quick-notes" title="Přejít na Rychlé poznámky">
                                    ${this.svg("quickNote", 15, "#323130")} Rychlé poznámky
                                </button>
                            ` : ""}
                        </aside>

                        <!-- 4B. Pages Pane (White) -->
                        <aside class="no-pages-pane" style="width:${s.pagesPaneWidth}px;">
                            <div class="no-pages-toolbar">
                                <button class="no-add-page-btn" id="no-btn-add-page">
                                    ${this.svg("addPage", 14, "#7719aa")} Přidat stránku
                                </button>
                                <button class="no-sort-btn" id="no-btn-sort" data-no-popover-trigger="sort" title="Seřadit stránky">
                                    ${this.svg("sort", 15, "#484644")}
                                </button>
                            </div>
                            ${pages.map((pg, idx) => `
                                <div class="no-page-card ${s.activePageId === pg.id ? "active" : ""} ${pg.isSubpage ? "subpage" : ""} ${pg.unread ? "unread" : ""}"
                                     data-no-page="${pg.id}"
                                     data-no-page-index="${idx}"
                                     title="${this.escapeHtml(pg.title)}">
                                    ${pg.unread ? `<span class="no-page-unread-dot" title="Nepřečtená stránka"></span>` : ""}
                                    <div class="no-page-card-title">${this.escapeHtml(pg.title || "Nepojmenovaná stránka")}</div>
                                </div>
                            `).join("")}
                        </aside>
                    ` : ""}

                    <!-- 4C. Main Canvas -->
                    <main class="no-canvas ${s.darkCanvas ? "dark-canvas" : ""} ${s.ruleStyle === "lines" ? "rule-lines" : s.ruleStyle === "grid" ? "rule-grid" : ""}"
                          id="no-main-canvas"
                          style="background-color:${this.escapeHtml(canvasBg)};">
                        <div class="no-canvas-topbar">
                            <div class="no-canvas-search-wrap">
                                <div class="no-canvas-search-box">
                                    ${this.svg("search", 13, "#323130")}
                                    <input type="text"
                                           id="no-canvas-search-input"
                                           value="${this.escapeHtml(s.searchQuery)}"
                                           placeholder="Prohledat poznámkové bloky"
                                           autocomplete="off">
                                    <button class="no-canvas-search-chev" id="no-search-scope-btn" title="Vybrat rozsah hledání">
                                        ${this.svg("chevronDown", 11, "#323130")}
                                    </button>
                                </div>
                                ${s.searchScopeOpen ? this.renderSearchScopeDropdown() : ""}
                                ${s.searchResultsOpen && s.searchQuery.trim() ? `
                                    <div class="no-scope-dropdown" style="width:270px;max-height:240px;overflow-y:auto;">
                                        <div style="padding:4px 10px;font-size:10.5px;color:#605e5c;border-bottom:1px solid #edebe9;">
                                            Rozsah: <strong>${this.escapeHtml(s.searchScope)}</strong>
                                        </div>
                                        ${searchResults.length ? searchResults.map(r => `
                                            <div class="no-search-res-item" data-no-jump-sec="${r.section.id}" data-no-jump-pg="${r.page.id}">
                                                <span>${this.escapeHtml(r.page.title)}</span>
                                                <span class="no-search-res-sub">${this.escapeHtml(r.section.name)}</span>
                                            </div>
                                        `).join("") : `<div style="padding:8px 10px;color:#605e5c;">Nic nenalezeno.</div>`}
                                    </div>
                                ` : ""}
                            </div>
                            <button class="no-fullpage-btn" id="no-fullpage-toggle" title="${s.fullPageMode ? "Ukončit zobrazení celé stránky" : "Zobrazení celé stránky"}">
                                ${this.svg(s.fullPageMode ? "shrink" : "expand", 15, s.darkCanvas ? "#f3f2f1" : "#323130")}
                            </button>
                        </div>

                        ${activeSec?.locked ? `
                            <div class="no-lock-screen">
                                <div style="margin-bottom:10px;display:flex;justify-content:center;">${this.svg("lock", 36)}</div>
                                <h3 style="margin:0 0 6px;">Tento oddíl je chráněn heslem</h3>
                                <p style="color:#605e5c;margin:0 0 14px;font-size:12px;">Pro zobrazení oddílu „${this.escapeHtml(activeSec.name)}“ zadejte heslo.</p>
                                <div style="display:flex;gap:8px;justify-content:center;">
                                    <input type="password" id="no-unlock-input" class="no-field-input" style="max-width:190px;" placeholder="Heslo">
                                    <button class="no-primary-btn" id="no-unlock-btn">Odemknout</button>
                                </div>
                            </div>
                        ` : `
                            <div class="no-canvas-inner" style="transform:scale(${s.zoom / 100}); width:${s.zoom > 100 ? Math.round(10000 / s.zoom) + "%" : "100%"};">
                                ${!s.hidePageTitle ? `
                                    <div class="no-canvas-header-block">
                                        <div class="no-canvas-title" id="no-canvas-title" contenteditable="true" spellcheck="false">${this.escapeHtml(activePg?.title || "")}</div>
                                        <hr class="no-canvas-title-rule">
                                        <div class="no-canvas-timestamp">
                                            <span>${this.escapeHtml(activePg?.createdAt || "")}</span>
                                            ${!s.authorsHidden ? `<span style="opacity:0.75;">Jana Testovací</span>` : ""}
                                        </div>
                                    </div>
                                ` : ""}

                                <div class="no-note-container" id="no-note-container">
                                    <div class="no-note-drag-handle" title="Kontejner poznámky">
                                        <span class="no-note-drag-dot"></span>
                                        <span class="no-note-drag-dot"></span>
                                        <span class="no-note-drag-dot"></span>
                                        <span class="no-note-drag-dot"></span>
                                    </div>
                                    <div class="no-canvas-body" id="no-canvas-body" contenteditable="true">${activePg?.content || ""}</div>
                                </div>

                                ${s.rulerVisible ? `<div class="no-ruler" title="Pravítko"></div>` : ""}

                                <svg class="no-ink-layer ${s.activePen ? "drawing" : ""}" id="no-ink-layer">
                                    ${(activePg?.inkPaths || []).map(p =>
                                        `<path d="${p.d}" stroke="${p.color}" stroke-width="${p.width}" stroke-opacity="${p.opacity}" stroke-linecap="round" stroke-linejoin="round" fill="none"/>`
                                    ).join("")}
                                </svg>
                            </div>
                        `}
                    </main>

                    <!-- 4D. Optional Sticky Notes Side Panel -->
                    ${s.stickyOpen && !s.fullPageMode ? this.renderStickyPanel() : ""}

                    <!-- 5. BACKSTAGE OVERLAY (SOUBOR) -->
                    ${s.backstageOpen ? this.renderBackstage() : ""}
                </div>

                <!-- 6. PORTALS: POPOVER, CONTEXT MENU, MODAL -->
                ${s.popover ? this.renderPopover() : ""}
                ${s.ctxMenu.open ? this.renderContextMenu() : ""}
                ${s.modal ? this.renderModal() : ""}
            </div>
        `;

        this.clampContextMenu();
        this.bindEvents();
    },

    renderSearchScopeDropdown() {
        const s = this.state;
        const scopes = [
            "Najít na této stránce (Ctrl+F)",
            "Tento oddíl",
            "Tato skupina oddílu",
            "Tento poznámkový blok",
            "Všechny poznámkové bloky"
        ];
        return `
            <div class="no-scope-dropdown" id="no-scope-dropdown">
                ${scopes.map(sc => `
                    <div class="no-scope-row" data-no-searchscope="${this.escapeHtml(sc)}">
                        <span class="no-scope-check">${s.searchScope === sc ? "✓" : ""}</span>
                        <span>${this.escapeHtml(sc)}</span>
                    </div>
                `).join("")}
                <div class="no-ctx-sep"></div>
                <div class="no-scope-row" data-no-set-default-scope="1">
                    <span class="no-scope-check"></span>
                    <span>Nastavit tento obor jako výchozí</span>
                </div>
            </div>
        `;
    },

    renderStickyPanel() {
        return `
            <aside class="no-sticky-panel">
                <div class="no-sticky-head">
                    <span style="display:flex;align-items:center;gap:6px;">${this.svg("sticky", 15)} Sticky Notes</span>
                    <div style="display:flex;gap:4px;">
                        <button class="no-rbtn-sm" id="no-sticky-add" title="Nová poznámka">${this.svg("plus", 14)}</button>
                        <button class="no-rbtn-sm" id="no-sticky-close" title="Zavřít">✕</button>
                    </div>
                </div>
                <div class="no-sticky-list">
                    ${this.state.stickyNotes.map(n => `
                        <div class="no-sticky-card" style="background:${this.escapeHtml(n.color)};">
                            <div style="display:flex;justify-content:flex-end;">
                                <button class="no-rbtn-sm" style="height:18px;min-width:18px;font-size:10px;" data-no-sticky-del="${n.id}" title="Smazat">✕</button>
                            </div>
                            <textarea data-no-sticky-edit="${n.id}" placeholder="Napsat rychlou poznámku...">${this.escapeHtml(n.text)}</textarea>
                        </div>
                    `).join("")}
                </div>
            </aside>
        `;
    },

    // ========================================================================
    // RIBBON TABS (151244 - 151354 + Picture Format)
    // ========================================================================
    renderRibbon(tab) {
        const s = this.state;
        if (tab === "home") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-ribbon-paste" title="Vložit">
                                ${this.svg("paste", 22)}<span>Vložit ⌄</span>
                            </button>
                            <div class="no-rgroup-col">
                                <button class="no-rbtn-sm label-btn" data-no-fmt="cut">✂ Vyjmout</button>
                                <button class="no-rbtn-sm label-btn" data-no-fmt="copy">📄 Kopírovat</button>
                                <button class="no-rbtn-sm label-btn" data-no-deco="Kopírovat formát">🖌 Kopírovat formát</button>
                            </div>
                        </div>
                        <div class="no-rgroup-title">Schránka</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <div class="no-rgroup-col" style="gap:4px;">
                                <div class="no-rgroup-row">
                                    <select class="no-rselect" id="no-font-family" style="width:82px;">
                                        <option value="Calibri">Calibri</option>
                                        <option value="Segoe UI">Segoe UI</option>
                                        <option value="Arial">Arial</option>
                                        <option value="Consolas">Consolas</option>
                                    </select>
                                    <select class="no-rselect" id="no-font-size" style="width:42px;">
                                        <option value="2">10</option>
                                        <option value="3" selected>11</option>
                                        <option value="4">14</option>
                                        <option value="5">18</option>
                                        <option value="6">24</option>
                                    </select>
                                    <div class="no-rsep-v"></div>
                                    <button class="no-rbtn-sm" data-no-fmt="insertUnorderedList" title="Odrážky">•≡</button>
                                    <button class="no-rbtn-sm" data-no-fmt="insertOrderedList" title="Číslování">1≡</button>
                                    <button class="no-rbtn-sm" data-no-fmt="indent" title="Zvětšit odsazení">⇥</button>
                                    <button class="no-rbtn-sm" data-no-fmt="outdent" title="Zmenšit odsazení">⇤</button>
                                </div>
                                <div class="no-rgroup-row">
                                    <button class="no-rbtn-sm" data-no-fmt="bold" title="Tučné (Ctrl+B)"><b>B</b></button>
                                    <button class="no-rbtn-sm" data-no-fmt="italic" title="Kurzíva (Ctrl+I)"><i>I</i></button>
                                    <button class="no-rbtn-sm" data-no-fmt="underline" title="Podtržení (Ctrl+U)"><u>U</u></button>
                                    <button class="no-rbtn-sm" data-no-fmt="strikeThrough" title="Přeškrtnuté"><s>ab</s></button>
                                    <button class="no-rbtn-sm" data-no-fmt="subscript" title="Dolní index">x₂</button>
                                    <button class="no-rbtn-sm" data-no-fmt="superscript" title="Horní index">x²</button>
                                    <div class="no-rsep-v"></div>
                                    <button class="no-rbtn-sm" data-no-fmt="hiliteColor" data-no-fmtval="#fff100" title="Zvýraznění textu">
                                        <span style="border-bottom:3px solid #fff100;padding:0 1px;">ab</span>
                                    </button>
                                    <button class="no-rbtn-sm" data-no-fmt="foreColor" data-no-fmtval="#7719aa" title="Barva písma">
                                        <span style="border-bottom:3px solid #7719aa;font-weight:600;padding:0 1px;">A</span>
                                    </button>
                                    <button class="no-rbtn-sm" data-no-fmt="justifyLeft" title="Zarovnat vlevo">≡</button>
                                    <button class="no-rbtn-sm" data-no-fmt="removeFormat" title="Vymazat formátování">T×</button>
                                </div>
                            </div>
                        </div>
                        <div class="no-rgroup-title">Základní text</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <div class="no-styles-gallery">
                                <button class="no-style-chip" data-no-style="h1">Nadpis 1</button>
                                <button class="no-style-chip h2" data-no-style="h2">Nadpis 2</button>
                            </div>
                        </div>
                        <div class="no-rgroup-title">Styly</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content" style="gap:3px;">
                            <div class="no-tags-gallery">
                                <button class="no-tag-chip" id="no-task-tag" title="Úkol (Ctrl+1)">
                                    ${this.svg("todoCircle", 15)} <span>Úkol (Ctrl+1)</span>
                                </button>
                                <button class="no-tag-chip" id="no-important-tag" title="Důležité (Ctrl+2)">
                                    ${this.svg("starTag", 15)} <span>Důležité (Ctrl+2)</span>
                                </button>
                            </div>
                            <button class="no-rbtn-lg" id="no-btn-task-lg" title="Značka úkolu">
                                ${this.svg("todoCircle", 22)}<span>Značka<br>úkolu</span>
                            </button>
                            <button class="no-rbtn-lg" id="no-btn-find-tags" title="Najít značky">
                                ${this.svg("findTags", 22)}<span>Najít<br>značky</span>
                            </button>
                            <button class="no-rbtn-lg" id="no-btn-outlook-tasks" data-no-popover-trigger="outlookTasks" title="Úkoly Outlooku">
                                ${this.svg("outlookFlag", 22)}<span>Úkoly<br>Outlooku ⌄</span>
                            </button>
                        </div>
                        <div class="no-rgroup-title">Značky</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-ribbon-outlook" title="Odeslat stránku e-mailem">
                                ${this.svg("mail", 22)}<span>Odeslat<br>stránku</span>
                            </button>
                        </div>
                        <div class="no-rgroup-title">E-mail</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-ribbon-meeting" data-no-popover-trigger="meetings" title="Podrobnosti schůzky">
                                ${this.svg("calendar", 22)}<span>Podrobnosti<br>schůzky</span>
                            </button>
                        </div>
                        <div class="no-rgroup-title">Schůzky</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-ribbon-teams" title="Sdílet do Teams">
                                ${this.svg("teams", 22)}<span>Sdílet do<br>Teams</span>
                            </button>
                        </div>
                        <div class="no-rgroup-title">Teams</div>
                    </div>

                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Diktovat">
                                ${this.svg("mic", 22)}<span>Diktovat</span>
                            </button>
                            <button class="no-rbtn-lg" data-no-deco="Přepsat">
                                ${this.svg("mail", 20)}<span>Přepsat ⌄</span>
                            </button>
                        </div>
                        <div class="no-rgroup-title">Hlas</div>
                    </div>
                </div>
            `;
        }

        if (tab === "insert") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Vložit volné místo"><span style="font-size:18px;">↕</span><span>Vložit volné<br>místo</span></button>
                        </div>
                        <div class="no-rgroup-title">Vložit</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-insert="table">${this.svg("table", 22)}<span>Tabulka ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Tabulky</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg accent" data-no-insert="printout">${this.svg("printout", 22)}<span>Výtisk<br>souboru</span></button>
                            <button class="no-rbtn-lg accent" data-no-insert="attachment">${this.svg("paperclip", 22)}<span>Soubor<br>jako příloha</span></button>
                            <button class="no-rbtn-lg" data-no-insert="excel">${this.svg("excel", 22)}<span>Tabulka ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Soubory</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-insert="clip">${this.svg("picture", 20)}<span>Výřez<br>obrazovky</span></button>
                            <button class="no-rbtn-lg" data-no-insert="picture">${this.svg("picture", 22)}<span>Obrázky ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Online video"><span style="font-size:18px;">▶</span><span>Online<br>video</span></button>
                        </div>
                        <div class="no-rgroup-title">Obrázky</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-insert="link">${this.svg("link", 22)}<span>Odkaz</span></button>
                        </div>
                        <div class="no-rgroup-title">Odkazy</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Součásti Loop">${this.svg("loop", 22)}<span>Součásti<br>Loop ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Spolupracovat</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-insert="date"><span style="font-size:17px;">📅</span><span>Datum</span></button>
                            <button class="no-rbtn-lg" data-no-insert="time"><span style="font-size:17px;">🕒</span><span>Čas</span></button>
                            <button class="no-rbtn-lg" data-no-insert="datetime"><span style="font-size:17px;">🗓</span><span>Datum<br>a čas</span></button>
                        </div>
                        <div class="no-rgroup-title">Časové razítko</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-btn-templates" data-no-popover-trigger="templates">${this.svg("printout", 22)}<span>Šablony<br>stránek ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Stránky</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Rovnice"><span style="font-size:18px;font-family:serif;">π</span><span>Rovnice ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Symbol"><span style="font-size:18px;font-family:serif;">Ω</span><span>Symbol ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Symboly</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Nálepky"><span style="font-size:18px;">☺</span><span>Nálepky</span></button>
                        </div>
                        <div class="no-rgroup-title">Další</div>
                    </div>
                </div>
            `;
        }

        if (tab === "draw") {
            const pens = [
                { id: "eraser", label: "Guma", color: "#f19bb4", width: 10, opacity: 1, isEraser: true },
                { id: "black", label: "Černé pero", color: "#1a1a1a", width: 2.5, opacity: 1 },
                { id: "red", label: "Červené pero", color: "#d13438", width: 2.5, opacity: 1 },
                { id: "purple", label: "Fialové pero", color: "#7719aa", width: 3, opacity: 1 },
                { id: "yellow", label: "Zvýrazňovač", color: "#fff100", width: 12, opacity: 0.45 },
                { id: "blue", label: "Modré pero", color: "#0078d4", width: 2.5, opacity: 1 },
                { id: "green", label: "Zelené pero", color: "#107c10", width: 2.5, opacity: 1 }
            ];
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <div class="no-rgroup-col">
                                <button class="no-rbtn-sm" id="no-draw-undo" title="Zpět">${this.svg("undo", 14)}</button>
                                <button class="no-rbtn-sm" data-no-deco="Znovu" title="Znovu">${this.svg("redo", 14)}</button>
                            </div>
                        </div>
                        <div class="no-rgroup-title">Zpět</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg ${!s.activePen ? "active" : ""}" id="no-draw-select"><span style="font-size:18px;">↖</span><span>Vybrat</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Laso"><span style="font-size:18px;">◯</span><span>Laso</span></button>
                        </div>
                        <div class="no-rgroup-title">Výběr</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content" style="gap:3px;">
                            ${pens.map(p => `
                                <button class="no-pen-btn ${s.activePen?.id === p.id ? "active" : ""}" data-no-pen="${p.id}" title="${this.escapeHtml(p.label)}">
                                    ${p.isEraser
                                        ? `<span style="width:14px;height:36px;background:${p.color};border:1px solid #323130;border-radius:3px 3px 1px 1px;display:block;"></span>`
                                        : `<span style="width:12px;height:38px;background:${p.color};border:1px solid #323130;border-radius:2px 2px 6px 6px;display:block;"></span>`
                                    }
                                </button>
                            `).join("")}
                            <button class="no-rbtn-lg" id="no-draw-clear" title="Smazat tahy"><span style="font-size:16px;color:#107c10;">＋</span><span>Vyčistit</span></button>
                        </div>
                        <div class="no-rgroup-title">Nástroje kreslení</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Ruka pro posouvání"><span style="font-size:18px;">✋</span><span>Ruka pro<br>posouvání</span></button>
                        </div>
                        <div class="no-rgroup-title">Režim vstupu</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg ${s.rulerVisible ? "active" : ""}" id="no-draw-ruler">${this.svg("ruler", 22)}<span>Pravítko</span></button>
                        </div>
                        <div class="no-rgroup-title">Šablony</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Obrazce"><span style="font-size:18px;">◩</span><span>Obrazce ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Rukopis na text"><span style="font-size:16px;font-style:italic;">a</span><span>Rukopis<br>na text</span></button>
                        </div>
                        <div class="no-rgroup-title">Obrazce & Text</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg ${s.fullPageMode ? "active" : ""}" id="no-draw-fullpage">${this.svg("expand", 20)}<span>Zobrazení<br>celé stránky</span></button>
                        </div>
                        <div class="no-rgroup-title">Režim</div>
                    </div>
                </div>
            `;
        }

        if (tab === "history") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-hist-next-unread"><span style="font-size:18px;">📄</span><span>Další<br>nepřečtená</span></button>
                            <button class="no-rbtn-lg" id="no-hist-toggle-read"><span style="font-size:18px;">☑</span><span>Označit jako<br>přečtenou</span></button>
                        </div>
                        <div class="no-rgroup-title">Nepřečteno</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Poslední úpravy"><span style="font-size:18px;">🕘</span><span>Poslední<br>úpravy ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Najít podle autora">${this.svg("people", 20)}<span>Najít podle<br>autora</span></button>
                            <button class="no-rbtn-lg ${s.authorsHidden ? "active" : ""}" id="no-hist-authors"><span style="font-size:18px;">👤</span><span>${s.authorsHidden ? "Zobrazit" : "Skrýt"}<br>autory</span></button>
                        </div>
                        <div class="no-rgroup-title">Autoři</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-hist-versions">${this.svg("printout", 22)}<span>Verze<br>stránek ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Koš poznámkového bloku"><span style="font-size:18px;">🗑</span><span>Koš pozn.<br>bloku ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Historie</div>
                    </div>
                </div>
            `;
        }

        if (tab === "review") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Pravopis"><span style="font-size:16px;font-weight:700;color:#107c10;">abc✓</span><span>Pravopis</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Tezaurus"><span style="font-size:18px;">📖</span><span>Tezaurus</span></button>
                        </div>
                        <div class="no-rgroup-title">Pravopis</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Zkontrolovat přístupnost"><span style="font-size:18px;">♿</span><span>Zkontrolovat<br>přístupnost</span></button>
                        </div>
                        <div class="no-rgroup-title">Přístupnost</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-rev-translate"><span style="font-size:18px;">🌐</span><span>Přeložit ⌄</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Jazyk"><span style="font-size:17px;">A/가</span><span>Jazyk ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Jazyk</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg accent" id="no-rev-password">${this.svg("lock", 22)}<span>Heslo</span></button>
                        </div>
                        <div class="no-rgroup-title">Oddíl</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Propojené poznámky">${this.svg("onenoteLogo", 22)}<span>Propojené<br>poznámky</span></button>
                        </div>
                        <div class="no-rgroup-title">Poznámky</div>
                    </div>
                </div>
            `;
        }

        if (tab === "view") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg ${!s.fullPageMode ? "active" : ""}" id="no-view-normal">${this.svg("quickNote", 20)}<span>Normální<br>zobrazení</span></button>
                            <button class="no-rbtn-lg ${s.fullPageMode ? "active" : ""}" id="no-view-full">${this.svg("expand", 20)}<span>Zobrazení<br>celé stránky</span></button>
                            <button class="no-rbtn-lg" data-no-deco="Ukotvit na ploše"><span style="font-size:18px;">◫</span><span>Ukotvit<br>na ploše</span></button>
                        </div>
                        <div class="no-rgroup-title">Zobrazení</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-deco="Rozložení karet"><span style="font-size:18px;">◧</span><span>Rozložení<br>karet ⌄</span></button>
                        </div>
                        <div class="no-rgroup-title">Rozložení</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-view-color" data-no-popover-trigger="pageColor"><span style="font-size:18px;">🎨</span><span>Barva<br>stránky ⌄</span></button>
                            <button class="no-rbtn-lg" id="no-view-rules" data-no-popover-trigger="ruleLines"><span style="font-size:18px;">☰</span><span>Linkování<br>stránky ⌄</span></button>
                            <button class="no-rbtn-lg ${s.hidePageTitle ? "active" : ""}" id="no-view-hide-title"><span style="font-size:18px;">⊟</span><span>Skrýt název<br>stránky</span></button>
                            <button class="no-rbtn-lg ${s.darkCanvas ? "active" : ""}" id="no-view-dark">${this.svg("moon", 20)}<span>Přepnout<br>pozadí</span></button>
                        </div>
                        <div class="no-rgroup-title">Vzhled stránky</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content" style="gap:4px;">
                            <button class="no-rbtn-lg" id="no-zoom-out"><span style="font-size:18px;">⊖</span><span>Oddálit</span></button>
                            <button class="no-rbtn-lg" id="no-zoom-in"><span style="font-size:18px;">⊕</span><span>Přiblížit</span></button>
                            <div class="no-rgroup-col">
                                <select class="no-rselect" id="no-zoom-select">
                                    ${[75, 100, 125, 150].map(z => `<option value="${z}" ${s.zoom === z ? "selected" : ""}>${z}%</option>`).join("")}
                                </select>
                                <button class="no-rbtn-sm label-btn" id="no-zoom-100">100%</button>
                            </div>
                        </div>
                        <div class="no-rgroup-title">Lupa</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" id="no-view-quicknote">${this.svg("sticky", 20)}<span>Nová rychlá<br>poznámka</span></button>
                        </div>
                        <div class="no-rgroup-title">Okno</div>
                    </div>
                </div>
            `;
        }

        if (tab === "pictureFormat") {
            return `
                <div class="no-ribbon-groups">
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-img-action="ocr">${this.svg("search", 20)}<span>Kopírovat text<br>z obrázku</span></button>
                            <button class="no-rbtn-lg" data-no-img-action="rotate90"><span style="font-size:18px;">↻</span><span>Otočit<br>o 90°</span></button>
                            <button class="no-rbtn-lg" data-no-img-action="crop"><span style="font-size:18px;">✂</span><span>Oříznout</span></button>
                        </div>
                        <div class="no-rgroup-title">Úpravy</div>
                    </div>
                    <div class="no-rgroup">
                        <div class="no-rgroup-content">
                            <button class="no-rbtn-lg" data-no-img-action="bg">${this.svg("picture", 20)}<span>Nastavit jako<br>pozadí</span></button>
                            <button class="no-rbtn-lg" data-no-img-action="alt"><span style="font-size:18px;">Aa</span><span>Alternativní<br>text</span></button>
                            <button class="no-rbtn-lg" data-no-img-action="reset"><span style="font-size:18px;">↺</span><span>Obnovit<br>velikost</span></button>
                            <button class="no-rbtn-lg" data-no-img-action="delete"><span style="font-size:18px;color:#c42b1c;">✕</span><span>Odstranit</span></button>
                        </div>
                        <div class="no-rgroup-title">Uspořádat</div>
                    </div>
                </div>
            `;
        }

        return `
            <div class="no-ribbon-groups">
                <div class="no-rgroup">
                    <div class="no-rgroup-content">
                        <button class="no-rbtn-lg" data-no-deco="Nápověda"><span style="font-size:18px;">❓</span><span>Nápověda</span></button>
                        <button class="no-rbtn-lg" data-no-deco="Školení"><span style="font-size:18px;">🎓</span><span>Školení</span></button>
                        <button class="no-rbtn-lg" data-no-deco="Co je nového"><span style="font-size:18px;">✨</span><span>Co je<br>nového</span></button>
                        <button class="no-rbtn-lg" data-no-deco="Klávesové zkratky: Ctrl+1 úkol, Ctrl+K odkaz, Ctrl+N stránka, Ctrl+F hledat"><span style="font-size:18px;">⌨</span><span>Klávesové<br>zkratky</span></button>
                    </div>
                    <div class="no-rgroup-title">Podpora</div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // BACKSTAGE (SOUBOR - 150448.png)
    // ========================================================================
    renderBackstage() {
        const s = this.state;
        const t = s.backstageTab;
        const nbUrl = "https://firma-priklad.sharepoint.com/personal/jana_testovaci/projekt-testovaci-firma";
        const navItems = [
            { id: "info", label: "Informace" },
            { id: "new", label: "Nový" },
            { id: "open", label: "Otevřít" },
            { id: "save", label: "Uložit kopii" },
            { id: "print", label: "Tisk" },
            { id: "share", label: "Sdílet" },
            { id: "export", label: "Exportovat" },
            { id: "send", label: "Poslat" }
        ];

        return `
            <div class="no-backstage" id="no-backstage-root">
                <aside class="no-bs-sidebar">
                    <button class="no-bs-back" id="no-bs-back-btn" title="Zpět">${this.svg("back", 15, "#323130")}</button>
                    ${navItems.map(item => `
                        <div class="no-bs-item ${t === item.id ? "active" : ""}" data-no-bstab="${item.id}">
                            <span>${item.label}</span>
                        </div>
                    `).join("")}
                    <div class="no-bs-spacer"></div>
                    <div class="no-bs-divider"></div>
                    <div class="no-bs-item ${t === "account" ? "active" : ""}" data-no-bstab="account">Účet</div>
                    <div class="no-bs-item ${t === "options" ? "active" : ""}" data-no-bstab="options">Možnosti</div>
                </aside>

                <main class="no-bs-content">
                    ${t === "info" ? `
                        <h2 class="no-bs-heading">Informace o poznámkovém bloku</h2>
                        <div class="no-bs-info-row">
                            <div id="no-bs-settings-wrap" style="position:relative;">
                                <button class="no-bs-tile" id="no-bs-settings-btn">
                                    ${this.svg("notebook", 32)}
                                    <span>Nastavení ${this.svg("chevronDown", 10, "#323130")}</span>
                                </button>
                                ${s.bsSettingsOpen ? `
                                    <div class="no-popover" style="top:96px;left:0;width:215px;">
                                        <div class="no-ctx-row" data-no-bs-setting="props">Vlastnosti</div>
                                        <div class="no-ctx-row" data-no-bs-setting="teams_pin">${this.svg("teams", 14)} Připnout do kanálu MS Teams</div>
                                        <div class="no-ctx-sep"></div>
                                        <div class="no-ctx-row" data-no-bs-setting="close">Zavřít tento poznámkový blok</div>
                                    </div>
                                ` : ""}
                            </div>

                            <div class="no-bs-nb-details">
                                <div class="no-bs-nb-name">${this.escapeHtml(s.activeNotebook)}</div>
                                <input class="no-bs-url-input" type="text" readonly value="${this.escapeHtml(nbUrl)}" title="${this.escapeHtml(nbUrl)}">
                                <div class="no-bs-links-row">
                                    <button class="no-bs-link-btn" id="no-bs-share-link">${this.svg("people", 14, "#7719aa")} Pozvěte ostatní do tohoto poznámkového bloku.</button>
                                    <button class="no-bs-link-btn" id="no-bs-view-nb">Zobrazit poznámkový blok</button>
                                </div>
                                <button class="no-bs-teams-btn" id="no-bs-teams-link">
                                    ${this.svg("teams", 16)} Připnout do kanálu MS Teams
                                </button>
                            </div>

                            <button class="no-bs-tile" id="no-bs-sync-btn">
                                ${this.svg("sync", 32)}
                                <span>Zobrazit stav synchronizace</span>
                            </button>

                            <button class="no-bs-tile" id="no-bs-backups-btn">
                                ${this.svg("folder", 32)}
                                <span>Otevřít zálohy</span>
                            </button>
                        </div>
                    ` : t === "share" ? `
                        <h2 class="no-bs-heading">Sdílet</h2>
                        <div class="no-bs-action-card">
                            <h3 style="margin:0 0 6px;font-size:14px;">Sdílet poznámkový blok</h3>
                            <p style="margin:0 0 12px;color:#605e5c;">Pozvěte kolegy z organizace Firma Příklad ke společné práci v reálném čase.</p>
                            <div style="display:flex;gap:8px;flex-wrap:wrap;">
                                <button class="no-primary-btn" id="no-bs-share-action">Pozvat ostatní...</button>
                                <button class="no-secondary-btn" id="no-bs-copy-link">Kopírovat odkaz</button>
                                <button class="no-bs-teams-btn" style="margin-top:0;" id="no-bs-teams-action">${this.svg("teams", 15)} Sdílet do kanálu Teams</button>
                            </div>
                        </div>
                    ` : t === "send" ? `
                        <h2 class="no-bs-heading">Poslat</h2>
                        <div class="no-bs-action-card">
                            <h3 style="margin:0 0 6px;font-size:14px;">Odeslat stránku e-mailem (Outlook)</h3>
                            <p style="margin:0 0 12px;color:#605e5c;">Aktuální stránka se vloží přímo do těla zprávy v aplikaci Microsoft Outlook.</p>
                            <button class="no-primary-btn" id="no-bs-send-outlook">Odeslat stránku</button>
                        </div>
                    ` : t === "account" ? `
                        <h2 class="no-bs-heading">Účet</h2>
                        <div class="no-bs-action-card" style="display:flex;align-items:center;gap:14px;">
                            <div class="no-avatar" style="width:44px;height:44px;font-size:16px;">JT</div>
                            <div>
                                <div style="font-weight:600;font-size:14px;">Jana Testovací</div>
                                <div style="color:#605e5c;">jana.testovaci@example.com</div>
                                <div style="color:#7719aa;font-size:11.5px;margin-top:2px;">Microsoft 365 • Firma Příklad</div>
                            </div>
                        </div>
                    ` : `
                        <h2 class="no-bs-heading">${this.escapeHtml(navItems.find(i => i.id === t)?.label || "Možnosti")}</h2>
                        <div class="no-bs-action-card">
                            <p style="margin:0;color:#605e5c;">Sekce „${this.escapeHtml(t)}“ je v této interaktivní ukázce připravena pro seznámení se strukturou nabídky Soubor.</p>
                        </div>
                    `}
                </main>
            </div>
        `;
    },

    // ========================================================================
    // POPOVERS (Share, Sort, Meetings, Templates, Outlook Tasks, Page Color, Rule Lines)
    // ========================================================================
    renderPopover() {
        const p = this.state.popover;
        if (!p) return "";
        const style = `left:${p.left}px; top:${p.top}px;`;

        if (p.type === "share") {
            return `
                <div class="no-popover" style="${style} width:255px;">
                    <div class="no-ctx-row" data-no-share-opt="dialog">${this.svg("people", 15, "#7719aa")} <span class="no-ctx-label">Sdílet poznámkový blok...</span></div>
                    <div class="no-ctx-row" data-no-share-opt="copy">${this.svg("link", 15, "#323130")} <span class="no-ctx-label">Kopírovat odkaz</span></div>
                    <div class="no-ctx-sep"></div>
                    <div class="no-ctx-row" data-no-share-opt="teams">${this.svg("teams", 15)} <span class="no-ctx-label">Sdílet do kanálu Teams</span></div>
                </div>
            `;
        }

        if (p.type === "sort") {
            const opts = [
                { id: "none", label: "Žádné" },
                { id: "alpha", label: "Podle abecedy" },
                { id: "created", label: "Podle data vytvoření" },
                { id: "updated", label: "Podle data úpravy" }
            ];
            return `
                <div class="no-popover" style="${style} width:195px;">
                    ${opts.map(o => `
                        <div class="no-ctx-row" data-no-sort-mode="${o.id}">
                            <span class="no-scope-check">${this.state.sortMode === o.id ? "✓" : ""}</span>
                            <span class="no-ctx-label">${o.label}</span>
                        </div>
                    `).join("")}
                </div>
            `;
        }

        if (p.type === "meetings") {
            const meetings = [
                { title: "Ranní stand-up týmu", date: "úterý 20. října 2026, 09:00–09:30", location: "Teams – Denní porady", attendees: ["Jana Testovací", "Petr Novák"] },
                { title: "Revize projektu Firma Příklad", date: "úterý 20. října 2026, 13:00–14:00", location: "Zasedací místnost B2", attendees: ["Jana Testovací", "Eva Dvořáková", "Tomáš Svoboda"] },
                { title: "Plánování sprintu", date: "úterý 20. října 2026, 15:30–16:30", location: "Microsoft Teams", attendees: ["Jana Testovací", "Petr Novák", "Eva Dvořáková"] }
            ];
            return `
                <div class="no-popover" style="${style} width:295px;">
                    <div style="padding:5px 12px;font-size:11px;font-weight:600;color:#605e5c;border-bottom:1px solid #edebe9;">Dnešní schůzky (Outlook)</div>
                    ${meetings.map((m, idx) => `
                        <div class="no-ctx-row" data-no-meeting-idx="${idx}" style="align-items:flex-start;flex-direction:column;gap:1px;">
                            <div style="font-weight:600;">${this.escapeHtml(m.title)}</div>
                            <div style="font-size:11px;color:#605e5c;">${this.escapeHtml(m.date)}</div>
                        </div>
                    `).join("")}
                </div>
            `;
        }

        if (p.type === "templates") {
            return `
                <div class="no-popover" style="${style} width:230px;">
                    <div class="no-ctx-row" data-no-template="meeting">📅 Jednoduché poznámky ze schůzky</div>
                    <div class="no-ctx-row" data-no-template="project">📋 Přehled projektu</div>
                    <div class="no-ctx-row" data-no-template="todo">☑️ Denní seznam úkolů</div>
                </div>
            `;
        }

        if (p.type === "outlookTasks") {
            return `
                <div class="no-popover" style="${style} width:185px;">
                    <div class="no-ctx-row" data-no-otask="Dnes">🚩 Dnes</div>
                    <div class="no-ctx-row" data-no-otask="Zítra">🚩 Zítra</div>
                    <div class="no-ctx-row" data-no-otask="Tento týden">🚩 Tento týden</div>
                    <div class="no-ctx-row" data-no-otask="Příští týden">🚩 Příští týden</div>
                </div>
            `;
        }

        if (p.type === "pageColor") {
            const colors = ["#ffffff", "#fff9e6", "#eef7ee", "#edf4fc", "#f7eef9", "#fdeee9", "#f2f2f2", "#e8f6f6"];
            return `
                <div class="no-popover" style="${style} width:140px;">
                    <div class="no-swatch-grid">
                        ${colors.map(c => `<button class="no-swatch-btn" style="background:${c};" data-no-page-color="${c}" title="${c}"></button>`).join("")}
                    </div>
                </div>
            `;
        }

        if (p.type === "ruleLines") {
            return `
                <div class="no-popover" style="${style} width:180px;">
                    <div class="no-ctx-row" data-no-rule="none"><span class="no-scope-check">${this.state.ruleStyle === "none" ? "✓" : ""}</span>Žádné</div>
                    <div class="no-ctx-row" data-no-rule="lines"><span class="no-scope-check">${this.state.ruleStyle === "lines" ? "✓" : ""}</span>Linkované řádky</div>
                    <div class="no-ctx-row" data-no-rule="grid"><span class="no-scope-check">${this.state.ruleStyle === "grid" ? "✓" : ""}</span>Čtverečkovaná mřížka</div>
                </div>
            `;
        }

        return "";
    },

    // ========================================================================
    // ALL 4 RIGHT-CLICK CONTEXT MENUS + FLOATING MINI-TOOLBAR
    // ========================================================================
    renderContextMenu() {
        const cm = this.state.ctxMenu;
        const left = Math.max(4, Math.min(cm.x, window.innerWidth - 280));
        const top = Math.max(4, Math.min(cm.y, window.innerHeight - 360));
        const secColors = [
            { name: "Modrá", hex: "#0078d4" },
            { name: "Zelená", hex: "#107c10" },
            { name: "Oranžová", hex: "#d83b01" },
            { name: "Fialová", hex: "#7719aa" },
            { name: "Tyrkysová", hex: "#038387" },
            { name: "Purpurová", hex: "#c239b3" },
            { name: "Žlutá", hex: "#ca5010" },
            { name: "Šedá", hex: "#605e5c" }
        ];

        const miniToolbar = cm.type === "canvas" ? `
            <div class="no-mini-toolbar" id="no-mini-toolbar">
                <div class="no-mini-row">
                    <select class="no-rselect" style="width:68px;height:21px;" data-no-mini-font="1">
                        <option value="Calibri">Calibri</option>
                        <option value="Segoe UI">Segoe UI</option>
                        <option value="Arial">Arial</option>
                    </select>
                    <select class="no-rselect" style="width:40px;height:21px;" data-no-mini-size="1">
                        <option value="3">11</option>
                        <option value="4">14</option>
                        <option value="5">18</option>
                    </select>
                    <button class="no-mini-btn" data-no-mini="todo" title="Úkol (Ctrl+1)">${this.svg("todoCircle", 14)}</button>
                    <button class="no-mini-btn" data-no-mini="important" title="Důležité (Ctrl+2)">${this.svg("starTag", 14)}</button>
                    <button class="no-mini-btn" data-no-mini="flag" title="Úkol Outlooku">${this.svg("outlookFlag", 14)}</button>
                </div>
                <div class="no-mini-row">
                    <button class="no-mini-btn" data-no-mini="bold" title="Tučné"><b>B</b></button>
                    <button class="no-mini-btn" data-no-mini="italic" title="Kurzíva"><i>I</i></button>
                    <button class="no-mini-btn" data-no-mini="underline" title="Podtržení"><u>U</u></button>
                    <button class="no-mini-btn" data-no-mini="highlight" title="Zvýraznit"><span style="border-bottom:3px solid #fff100;">ab</span></button>
                    <button class="no-mini-btn" data-no-mini="foreColor" title="Barva"><span style="border-bottom:3px solid #7719aa;font-weight:600;">A</span></button>
                    <button class="no-mini-btn" data-no-mini="bullets" title="Odrážky">•≡</button>
                    <button class="no-mini-btn" data-no-mini="numbers" title="Číslování">1≡</button>
                    <button class="no-mini-btn" data-no-mini="clear" title="Vymazat formát">T×</button>
                </div>
            </div>
        ` : "";

        let menuHtml = "";

        if (cm.type === "canvas") {
            menuHtml = `
                <div class="no-ctx-row" data-no-ctxaction="copilot_add"><span class="no-ctx-ico">${this.svg("copilot", 15)}</span><span class="no-ctx-label">Přidat do nového zápisníku Copilota</span></div>
                <div class="no-ctx-row" data-no-ctxaction="cut"><span class="no-ctx-ico">✂</span><span class="no-ctx-label">Vyjmout</span></div>
                <div class="no-ctx-row" data-no-ctxaction="copy"><span class="no-ctx-ico">📄</span><span class="no-ctx-label">Kopírovat</span></div>
                <div class="no-ctx-row disabled"><span class="no-ctx-ico">📋</span><span class="no-ctx-label" style="color:#201f1e;font-weight:600;">Možnosti vložení:</span></div>
                <div class="no-ctx-paste-row">
                    <button class="no-ctx-paste-btn" data-no-ctxaction="paste_keep" title="Zachovat původní formátování">📋</button>
                    <button class="no-ctx-paste-btn" data-no-ctxaction="paste_merge" title="Sloučit formátování">⇄</button>
                    <button class="no-ctx-paste-btn" data-no-ctxaction="paste_text" title="Zachovat jen text">A</button>
                </div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="link"><span class="no-ctx-ico">${this.svg("link", 14)}</span><span class="no-ctx-label">Odkaz… (Ctrl+K)</span></div>
                <div class="no-ctx-row" data-no-ctxaction="copy_para_link"><span class="no-ctx-ico">🔗</span><span class="no-ctx-label">Kopírovat odkaz na odstavec</span></div>
                <div class="no-ctx-row" data-no-ctxaction="translate"><span class="no-ctx-ico">🌐</span><span class="no-ctx-label">Přeložit</span></div>
                <div class="no-ctx-row" data-no-ctx-submenu="table">
                    <span class="no-ctx-ico">${this.svg("table", 14)}</span>
                    <span class="no-ctx-label">Tabulka</span>
                    <span class="no-ctx-arrow">›</span>
                    ${cm.submenu === "table" ? `
                        <div class="no-ctx-submenu">
                            <div class="no-ctx-row" data-no-ctxaction="table_2x2">Vložit tabulku 2×2</div>
                            <div class="no-ctx-row" data-no-ctxaction="table_3x3">Vložit tabulku 3×3</div>
                            <div class="no-ctx-row" data-no-ctxaction="table_4x3">Vložit tabulku 4×3</div>
                        </div>
                    ` : ""}
                </div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row disabled"><span class="no-ctx-ico">👤</span><span class="no-ctx-label">Jana Testovací &nbsp;20.10.2026 15:07</span></div>
                <div class="no-ctx-row" data-no-ctxaction="contact_card"><span class="no-ctx-ico"></span><span class="no-ctx-label">Otevřít kartu kontaktu</span></div>
            `;
        } else if (cm.type === "page") {
            menuHtml = `
                <div class="no-ctx-row" data-no-ctxaction="copilot_add"><span class="no-ctx-ico">${this.svg("copilot", 15)}</span><span class="no-ctx-label">Přidat do nového zápisníku Copilota</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_rename"><span class="no-ctx-ico">✎</span><span class="no-ctx-label">Přejmenovat</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_delete"><span class="no-ctx-ico" style="color:#c42b1c;">✕</span><span class="no-ctx-label">Odstranit</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_cut"><span class="no-ctx-ico">✂</span><span class="no-ctx-label">Vyjmout</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_copy"><span class="no-ctx-ico">📄</span><span class="no-ctx-label">Kopírovat</span></div>
                <div class="no-ctx-row ${this.state.clipboardPage ? "" : "disabled"}" data-no-ctxaction="page_paste"><span class="no-ctx-ico">📋</span><span class="no-ctx-label">Vložit</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_copy_link"><span class="no-ctx-ico">🔗</span><span class="no-ctx-label">Kopírovat odkaz na stránku</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_move_copy"><span class="no-ctx-ico">⇄</span><span class="no-ctx-label">Přesunout nebo kopírovat… (Ctrl+Alt+M)</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_new"><span class="no-ctx-ico">${this.svg("addPage", 14)}</span><span class="no-ctx-label">Nová stránka (Ctrl+N)</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="page_subpage"><span class="no-ctx-ico">→</span><span class="no-ctx-label">Vytvořit podstránku</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_promote"><span class="no-ctx-ico">←</span><span class="no-ctx-label">Zvýšit úroveň podstránky</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_up"><span class="no-ctx-ico">↑</span><span class="no-ctx-label">Přesunout nahoru</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_down"><span class="no-ctx-ico">↓</span><span class="no-ctx-label">Dolů</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="pane_wider"><span class="no-ctx-ico"></span><span class="no-ctx-label">Zvětšit šířku navigačního podokna</span></div>
                <div class="no-ctx-row" data-no-ctxaction="pane_narrower"><span class="no-ctx-ico"></span><span class="no-ctx-label">Zmenšit šířku navigačního podokna</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="page_unread"><span class="no-ctx-ico">●</span><span class="no-ctx-label">Označit jako nepřečtenou (Ctrl+Q)</span></div>
                <div class="no-ctx-row" data-no-ctxaction="page_versions"><span class="no-ctx-ico">🕘</span><span class="no-ctx-label">Zobrazit verze stránky</span></div>
            `;
        } else if (cm.type === "section") {
            menuHtml = `
                <div class="no-ctx-row" data-no-ctxaction="sec_rename"><span class="no-ctx-ico">✎</span><span class="no-ctx-label">Přejmenovat</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_export"><span class="no-ctx-ico">📤</span><span class="no-ctx-label">Exportovat…</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_delete"><span class="no-ctx-ico" style="color:#c42b1c;">✕</span><span class="no-ctx-label">Odstranit</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_move_copy"><span class="no-ctx-ico">⇄</span><span class="no-ctx-label">Přesunout nebo zkopírovat…</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_merge"><span class="no-ctx-ico">▤</span><span class="no-ctx-label">Sloučit do jiného oddílu…</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_copy_link"><span class="no-ctx-ico">🔗</span><span class="no-ctx-label">Kopírovat odkaz na oddíl</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="new_sec"><span class="no-ctx-ico">${this.svg("plus", 14, "#7719aa")}</span><span class="no-ctx-label">Nový oddíl</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_new_group"><span class="no-ctx-ico">🗂</span><span class="no-ctx-label">Nová skupina oddílu</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_protect"><span class="no-ctx-ico">${this.svg("lock", 14)}</span><span class="no-ctx-label">Chránit tento oddíl heslem…</span></div>
                <div class="no-ctx-row" data-no-ctx-submenu="color">
                    <span class="no-ctx-ico">🎨</span>
                    <span class="no-ctx-label">Barva oddílu</span>
                    <span class="no-ctx-arrow">›</span>
                    ${cm.submenu === "color" ? `
                        <div class="no-ctx-submenu">
                            ${secColors.map(c => `
                                <div class="no-ctx-row" data-no-sec-color="${c.hex}">
                                    <span class="no-color-swatch" style="background:${c.hex};"></span>
                                    <span class="no-ctx-label">${c.name}</span>
                                </div>
                            `).join("")}
                        </div>
                    ` : ""}
                </div>
                <div class="no-ctx-row" data-no-ctxaction="sec_up"><span class="no-ctx-ico">↑</span><span class="no-ctx-label">Přesunout nahoru</span></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_down"><span class="no-ctx-ico">↓</span><span class="no-ctx-label">Dolů</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="sec_props"><span class="no-ctx-ico">ℹ</span><span class="no-ctx-label">Vlastnosti oddílu</span></div>
            `;
        } else if (cm.type === "image") {
            menuHtml = `
                <div class="no-ctx-row" data-no-ctxaction="img_cut"><span class="no-ctx-ico">✂</span><span class="no-ctx-label">Vyjmout</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_copy"><span class="no-ctx-ico">📄</span><span class="no-ctx-label">Kopírovat</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_ocr"><span class="no-ctx-ico">${this.svg("search", 14)}</span><span class="no-ctx-label">Kopírovat text z obrázku</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_save"><span class="no-ctx-ico">💾</span><span class="no-ctx-label">Uložit jako…</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="link"><span class="no-ctx-ico">${this.svg("link", 14)}</span><span class="no-ctx-label">Odkaz… (Ctrl+K)</span></div>
                <div class="no-ctx-row" data-no-ctxaction="copy_para_link"><span class="no-ctx-ico">🔗</span><span class="no-ctx-label">Kopírovat odkaz na odstavec</span></div>
                <div class="no-ctx-row" data-no-ctx-submenu="rotate">
                    <span class="no-ctx-ico">↻</span>
                    <span class="no-ctx-label">Otočit</span>
                    <span class="no-ctx-arrow">›</span>
                    ${cm.submenu === "rotate" ? `
                        <div class="no-ctx-submenu">
                            <div class="no-ctx-row" data-no-img-rot="90">Otočit o 90° vpravo</div>
                            <div class="no-ctx-row" data-no-img-rot="-90">Otočit o 90° vlevo</div>
                            <div class="no-ctx-row" data-no-img-rot="180">Otočit o 180°</div>
                        </div>
                    ` : ""}
                </div>
                <div class="no-ctx-row" data-no-ctxaction="img_crop"><span class="no-ctx-ico">✂</span><span class="no-ctx-label">Oříznout</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_reset"><span class="no-ctx-ico">↺</span><span class="no-ctx-label">Obnovit původní velikost</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_bg"><span class="no-ctx-ico">${this.svg("picture", 14)}</span><span class="no-ctx-label">Nastavit obrázek jako pozadí</span></div>
                <div class="no-ctx-row" data-no-ctxaction="img_alt"><span class="no-ctx-ico">Aa</span><span class="no-ctx-label">Alternativní text…</span></div>
                <div class="no-ctx-sep"></div>
                <div class="no-ctx-row" data-no-ctxaction="img_delete"><span class="no-ctx-ico" style="color:#c42b1c;">✕</span><span class="no-ctx-label">Odstranit obrázek</span></div>
            `;
        }

        return `
            <div class="no-ctx-portal" id="no-ctx-portal" style="left:${left}px; top:${top}px;">
                ${miniToolbar}
                <div class="no-ctx-menu">${menuHtml}</div>
            </div>
        `;
    },

    clampContextMenu() {
        const portal = this.container?.querySelector("#no-ctx-portal");
        if (!portal) return;
        const rect = portal.getBoundingClientRect();
        let left = rect.left;
        let top = rect.top;
        if (left + rect.width > window.innerWidth - 6) {
            left = Math.max(4, window.innerWidth - rect.width - 6);
        }
        if (top + rect.height > window.innerHeight - 6) {
            top = Math.max(4, window.innerHeight - rect.height - 6);
        }
        if (left < 4) left = 4;
        if (top < 4) top = 4;
        portal.style.left = `${left}px`;
        portal.style.top = `${top}px`;
    },

    // ========================================================================
    // MODALS
    // ========================================================================
    renderModal() {
        const m = this.state.modal;
        if (!m) return "";

        if (m.type === "link") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>Vložit odkaz (Ctrl+K)</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <div>
                                <label class="no-field-label">Text k zobrazení</label>
                                <input class="no-field-input" id="no-link-text" value="${this.escapeHtml(m.data.text)}">
                            </div>
                            <div>
                                <label class="no-field-label">Adresa (URL)</label>
                                <input class="no-field-input" id="no-link-url" value="${this.escapeHtml(m.data.url)}" placeholder="https://www.example.com">
                            </div>
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-secondary-btn" id="no-modal-cancel">Zrušit</button>
                            <button class="no-primary-btn" id="no-link-submit">OK</button>
                        </div>
                    </div>
                </div>
            `;
        }

        if (m.type === "share") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>Sdílet poznámkový blok</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <div style="font-size:12px;color:#605e5c;">Blok: <strong>${this.escapeHtml(this.state.activeNotebook)}</strong></div>
                            <div>
                                <label class="no-field-label">E-mail příjemce</label>
                                <input class="no-field-input" id="no-share-email" value="${this.escapeHtml(m.data.email)}" placeholder="kolega@example.com">
                            </div>
                            <div>
                                <label class="no-field-label">Oprávnění</label>
                                <select class="no-field-input" id="no-share-perm">
                                    <option>Může upravovat</option>
                                    <option>Může jen zobrazovat</option>
                                </select>
                            </div>
                            <div style="display:flex;gap:8px;margin-top:4px;">
                                <button class="no-secondary-btn" id="no-share-copy-btn">Kopírovat odkaz</button>
                                <button class="no-bs-teams-btn" style="margin-top:0;padding:6px 12px;" id="no-share-teams-btn">${this.svg("teams", 14)} Do Teams</button>
                            </div>
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-secondary-btn" id="no-modal-cancel">Zavřít</button>
                            <button class="no-primary-btn" id="no-share-submit">Odeslat pozvánku</button>
                        </div>
                    </div>
                </div>
            `;
        }

        if (m.type === "password") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>${m.data.mode === "remove" ? "Odebrat ochranu heslem" : "Chránit oddíl heslem"}</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <div style="font-size:12px;color:#605e5c;">Oddíl: <strong>${this.escapeHtml(m.data.sectionName)}</strong></div>
                            <div>
                                <label class="no-field-label">${m.data.mode === "remove" ? "Zadejte aktuální heslo" : "Nové heslo"}</label>
                                <input class="no-field-input" type="password" id="no-pw-input" placeholder="••••••••">
                            </div>
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-secondary-btn" id="no-modal-cancel">Zrušit</button>
                            <button class="no-primary-btn" id="no-pw-submit">${m.data.mode === "remove" ? "Odebrat heslo" : "Zamknout oddíl"}</button>
                        </div>
                    </div>
                </div>
            `;
        }

        if (m.type === "rename") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>Přejmenovat ${m.data.kind === "section" ? "oddíl" : "stránku"}</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <label class="no-field-label">Nový název</label>
                            <input class="no-field-input" id="no-rename-input" value="${this.escapeHtml(m.data.name)}">
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-secondary-btn" id="no-modal-cancel">Zrušit</button>
                            <button class="no-primary-btn" id="no-rename-submit">Uložit</button>
                        </div>
                    </div>
                </div>
            `;
        }

        if (m.type === "alt") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>Alternativní text</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <label class="no-field-label">Popis obrázku pro čtečky obrazovky</label>
                            <input class="no-field-input" id="no-alt-input" value="${this.escapeHtml(m.data.alt)}">
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-secondary-btn" id="no-modal-cancel">Zrušit</button>
                            <button class="no-primary-btn" id="no-alt-submit">Uložit</button>
                        </div>
                    </div>
                </div>
            `;
        }

        if (m.type === "info") {
            return `
                <div class="no-modal-backdrop" id="no-modal-backdrop">
                    <div class="no-modal">
                        <div class="no-modal-head"><span>${this.escapeHtml(m.data.title)}</span><button class="no-rbtn-sm" id="no-modal-close">✕</button></div>
                        <div class="no-modal-body">
                            <p style="margin:0;font-size:12.5px;line-height:1.5;">${this.escapeHtml(m.data.message)}</p>
                        </div>
                        <div class="no-modal-foot">
                            <button class="no-primary-btn" id="no-modal-cancel">OK</button>
                        </div>
                    </div>
                </div>
            `;
        }

        return "";
    },

    // ========================================================================
    // IMAGE MANIPULATION
    // ========================================================================
    runImageAction(action, imageId, value) {
        const pg = this.getActivePage();
        if (!pg) return;
        this.syncCanvasFromDom();
        const bodyEl = this.container?.querySelector("#no-canvas-body");
        const target = bodyEl?.querySelector(`[data-no-img-id="${imageId}"]`);
        if (!target) return;

        if (action === "ocr") {
            const text = "Firma Příklad • Synchronizace OneNote aktivní. Klikni pravým tlačítkem pro OCR, oříznutí nebo otočení.";
            this.state.clipboardText = text;
            this.emitInfo(`OCR rozpoznaný text byl zkopírován: „${text}“`);
            return;
        }
        if (action === "rotate90" || action === "rotate") {
            const cur = parseInt(target.getAttribute("data-rotation") || "0", 10);
            const delta = typeof value === "number" ? value : 90;
            const next = (cur + delta) % 360;
            target.setAttribute("data-rotation", String(next));
            target.style.transform = next ? `rotate(${next}deg)` : "";
        } else if (action === "crop") {
            target.classList.toggle("cropped");
            this.emitInfo("Oříznutí obrázku bylo přepnuto.");
        } else if (action === "bg") {
            target.classList.toggle("bg-image");
            this.emitInfo("Nastavení obrázku jako pozadí bylo přepnuto.");
        } else if (action === "reset") {
            target.classList.remove("cropped", "bg-image");
            target.setAttribute("data-rotation", "0");
            target.style.transform = "";
            this.emitInfo("Původní velikost a otočení obrázku byly obnoveny.");
        } else if (action === "alt") {
            this.state.modal = { type: "alt", data: { imageId, alt: target.getAttribute("data-alt") || "" } };
            this.render();
            return;
        } else if (action === "delete") {
            target.remove();
            this.state.selectedImageId = null;
            if (this.state.activeRibbonTab === "pictureFormat") this.state.activeRibbonTab = "home";
        }

        pg.content = bodyEl.innerHTML;
        pg.updatedAt = Date.now();
        this.render();
    },

    // ========================================================================
    // EVENT BINDING
    // ========================================================================
    bindEvents() {
        const c = this.container;
        const s = this.state;

        // Titlebar actions
        c.querySelector("#no-qat-back")?.addEventListener("click", () => {
            const prev = s.historyBackStack.pop();
            if (!prev) return;
            s.activeSectionId = prev.sectionId;
            s.activePageId = prev.pageId;
            this.render();
        });
        c.querySelector("#no-qat-undo")?.addEventListener("click", () => {
            const last = s.undoStack.pop();
            if (!last) return;
            const pg = this.getActivePage();
            if (pg && pg.id === last.pageId) {
                pg.content = last.content;
                pg.title = last.title;
            }
            this.render();
        });
        c.querySelector("#no-qat-more")?.addEventListener("click", () => {
            this.emitInfo("Panel Rychlý přístup lze v plné verzi libovolně přizpůsobit.");
        });
        c.querySelector("#no-avatar-btn")?.addEventListener("click", () => {
            this.emitInfo("Přihlášený účet: Jana Testovací (jana.testovaci@example.com) • Firma Příklad");
        });
        c.querySelectorAll("[data-no-win]").forEach(btn => {
            btn.addEventListener("click", () => {
                this.emitInfo("Ovládací prvky okna systému Windows jsou v této ukázce pouze informativní.");
            });
        });

        // Titlebar search input
        const tSearch = c.querySelector("#no-titlebar-search-input");
        tSearch?.addEventListener("input", () => {
            s.titleSearchQuery = tSearch.value;
            s.titleSearchOpen = true;
            this.render();
            const again = c.querySelector("#no-titlebar-search-input");
            again?.focus();
            again?.setSelectionRange(again.value.length, again.value.length);
        });
        tSearch?.addEventListener("focus", () => {
            if (s.titleSearchQuery.trim()) {
                s.titleSearchOpen = true;
                this.render();
                c.querySelector("#no-titlebar-search-input")?.focus();
            }
        });

        // Tab strip
        c.querySelector("#no-file-btn")?.addEventListener("click", () => {
            this.syncCanvasFromDom();
            s.backstageOpen = true;
            s.backstageTab = "info";
            this.render();
            this.emitAction("notebook_structure");
        });

        c.querySelectorAll("[data-no-rtab]").forEach(tabEl => {
            tabEl.addEventListener("click", () => {
                const targetTab = tabEl.getAttribute("data-no-rtab");
                this.syncCanvasFromDom();
                if (s.activeRibbonTab === targetTab && s.ribbonExpanded) {
                    s.ribbonExpanded = false;
                } else {
                    s.activeRibbonTab = targetTab;
                    s.ribbonExpanded = true;
                }
                this.render();
            });
        });

        c.querySelector("#no-ribbon-collapse-btn")?.addEventListener("click", () => {
            s.ribbonExpanded = false;
            this.render();
        });

        c.querySelector("#no-btn-sticky")?.addEventListener("click", () => {
            s.stickyOpen = !s.stickyOpen;
            this.render();
        });

        c.querySelector("#no-btn-share")?.addEventListener("click", (e) => {
            e.stopPropagation();
            if (s.popover?.type === "share") {
                s.popover = null;
                this.render();
            } else {
                this.openPopover("share", e.currentTarget);
            }
        });

        c.querySelector("#no-btn-feedback")?.addEventListener("click", () => {
            this.emitInfo("Spolupráce a komentáře jsou připraveny pro tým Firma Příklad.");
        });

        // Ribbon Home actions
        c.querySelector("#no-ribbon-paste")?.addEventListener("click", () => {
            if (s.clipboardText) this.appendToCanvas(`<p>${this.escapeHtml(s.clipboardText)}</p>`);
            else this.applyFormatCommand("paste");
        });
        c.querySelector("#no-font-family")?.addEventListener("change", (e) => this.applyFormatCommand("fontName", e.target.value));
        c.querySelector("#no-font-size")?.addEventListener("change", (e) => this.applyFormatCommand("fontSize", e.target.value));

        c.querySelectorAll("[data-no-fmt]").forEach(btn => {
            btn.addEventListener("click", () => {
                const cmd = btn.getAttribute("data-no-fmt");
                const val = btn.getAttribute("data-no-fmtval") || null;
                this.applyFormatCommand(cmd, val);
                if (["bold", "italic", "underline", "hiliteColor", "foreColor"].includes(cmd)) {
                    this.emitAction("format_text_link");
                }
            });
        });

        c.querySelectorAll("[data-no-style]").forEach(btn => {
            btn.addEventListener("click", () => {
                const tag = btn.getAttribute("data-no-style");
                this.applyFormatCommand("formatBlock", tag.toUpperCase());
            });
        });

        const triggerTask = () => {
            this.insertTaskRow();
            this.emitAction("organize_tasks");
            this.emitInfo("Zaškrtávací úkol (Ctrl+1) byl vložen do poznámek.");
        };
        c.querySelector("#no-task-tag")?.addEventListener("click", triggerTask);
        c.querySelector("#no-btn-task-lg")?.addEventListener("click", triggerTask);

        c.querySelector("#no-important-tag")?.addEventListener("click", () => {
            this.appendToCanvas(`<p>⭐ <strong>Důležité:</strong> <span>Poznámka k prioritě</span></p>`);
        });
        c.querySelector("#no-btn-find-tags")?.addEventListener("click", () => {
            this.emitInfo("Vyhledávání značek našlo aktivní položky úkolů na stránce.");
        });
        c.querySelector("#no-btn-outlook-tasks")?.addEventListener("click", (e) => {
            e.stopPropagation();
            this.openPopover("outlookTasks", e.currentTarget);
        });
        c.querySelector("#no-ribbon-outlook")?.addEventListener("click", () => {
            this.emitAction("outlook_integration");
            this.emitInfo("Stránka OneNotu byla odeslána e-mailem přes Microsoft Outlook.");
        });
        c.querySelector("#no-ribbon-meeting")?.addEventListener("click", (e) => {
            e.stopPropagation();
            this.openPopover("meetings", e.currentTarget);
        });
        c.querySelector("#no-ribbon-teams")?.addEventListener("click", () => {
            this.emitTeamsAction("teams_integration");
            this.emitInfo("Poznámkový blok byl propojen s kanálem v Microsoft Teams.");
        });

        // Ribbon Insert actions
        c.querySelectorAll("[data-no-insert]").forEach(btn => {
            btn.addEventListener("click", () => {
                const type = btn.getAttribute("data-no-insert");
                const ts = this.formatCzechTimestamp();
                if (type === "table") this.insertTable(2, 2);
                else if (type === "printout") this.insertPrintout("Specifikace_projektu.pdf");
                else if (type === "attachment") this.insertAttachment("Rozpocet_projektu.xlsx");
                else if (type === "excel") this.insertAttachment("Prehled_nakladu.xlsx");
                else if (type === "picture" || type === "clip") {
                    this.insertImageFrame(type === "clip" ? "Výřez obrazovky" : "Vložený obrázek");
                    this.emitAction("format_text_link");
                } else if (type === "link") this.openLinkModal();
                else if (type === "date") this.appendToCanvas(`<p>${this.escapeHtml(ts.dateStr)}</p>`);
                else if (type === "time") this.appendToCanvas(`<p>${this.escapeHtml(ts.timeStr)}</p>`);
                else if (type === "datetime") this.appendToCanvas(`<p>${this.escapeHtml(ts.shortStr)}</p>`);
            });
        });
        c.querySelector("#no-btn-templates")?.addEventListener("click", (e) => {
            e.stopPropagation();
            this.openPopover("templates", e.currentTarget);
        });

        // Ribbon Draw actions
        const penDefs = {
            eraser: { id: "eraser", color: s.darkCanvas ? "#1e1e1e" : "#ffffff", width: 18, opacity: 1 },
            black: { id: "black", color: "#1a1a1a", width: 2.5, opacity: 1 },
            red: { id: "red", color: "#d13438", width: 2.5, opacity: 1 },
            purple: { id: "purple", color: "#7719aa", width: 3, opacity: 1 },
            yellow: { id: "yellow", color: "#fff100", width: 12, opacity: 0.45 },
            blue: { id: "blue", color: "#0078d4", width: 2.5, opacity: 1 },
            green: { id: "green", color: "#107c10", width: 2.5, opacity: 1 }
        };
        c.querySelectorAll("[data-no-pen]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-no-pen");
                s.activePen = penDefs[id] || null;
                this.render();
            });
        });
        c.querySelector("#no-draw-select")?.addEventListener("click", () => { s.activePen = null; this.render(); });
        c.querySelector("#no-draw-ruler")?.addEventListener("click", () => { s.rulerVisible = !s.rulerVisible; this.render(); });
        c.querySelector("#no-draw-fullpage")?.addEventListener("click", () => { s.fullPageMode = !s.fullPageMode; this.render(); });
        c.querySelector("#no-draw-undo")?.addEventListener("click", () => {
            const pg = this.getActivePage();
            if (pg?.inkPaths?.length) { pg.inkPaths.pop(); this.render(); }
        });
        c.querySelector("#no-draw-clear")?.addEventListener("click", () => {
            const pg = this.getActivePage();
            if (pg) { pg.inkPaths = []; this.render(); }
        });

        // Freehand SVG ink drawing
        const inkLayer = c.querySelector("#no-ink-layer");
        if (inkLayer && s.activePen) {
            const toLocal = (ev) => {
                const r = inkLayer.getBoundingClientRect();
                const scale = s.zoom / 100 || 1;
                return { x: (ev.clientX - r.left) / scale, y: (ev.clientY - r.top) / scale };
            };
            inkLayer.addEventListener("pointerdown", (ev) => {
                const pg = this.getActivePage();
                if (!pg || !s.activePen) return;
                const pt = toLocal(ev);
                this._isDrawing = true;
                this._activeStroke = {
                    d: `M ${pt.x.toFixed(1)} ${pt.y.toFixed(1)}`,
                    color: s.activePen.color,
                    width: s.activePen.width,
                    opacity: s.activePen.opacity
                };
                pg.inkPaths = pg.inkPaths || [];
                pg.inkPaths.push(this._activeStroke);
                inkLayer.setPointerCapture?.(ev.pointerId);
                const pathEl = document.createElementNS("http://www.w3.org/2000/svg", "path");
                pathEl.setAttribute("d", this._activeStroke.d);
                pathEl.setAttribute("stroke", this._activeStroke.color);
                pathEl.setAttribute("stroke-width", String(this._activeStroke.width));
                pathEl.setAttribute("stroke-opacity", String(this._activeStroke.opacity));
                pathEl.setAttribute("stroke-linecap", "round");
                pathEl.setAttribute("stroke-linejoin", "round");
                pathEl.setAttribute("fill", "none");
                inkLayer.appendChild(pathEl);
                this._activePathEl = pathEl;
            });
            inkLayer.addEventListener("pointermove", (ev) => {
                if (!this._isDrawing || !this._activeStroke) return;
                const pt = toLocal(ev);
                this._activeStroke.d += ` L ${pt.x.toFixed(1)} ${pt.y.toFixed(1)}`;
                this._activePathEl?.setAttribute("d", this._activeStroke.d);
            });
            inkLayer.addEventListener("pointerup", () => {
                this._isDrawing = false;
                this._activeStroke = null;
                this._activePathEl = null;
            });
        }

        // Ribbon History
        c.querySelector("#no-hist-next-unread")?.addEventListener("click", () => {
            for (const sec of s.sections) {
                const pg = sec.pages.find(p => p.unread);
                if (pg) {
                    s.activeSectionId = sec.id;
                    s.activePageId = pg.id;
                    this.render();
                    return;
                }
            }
            this.emitInfo("Žádné další nepřečtené stránky.");
        });
        c.querySelector("#no-hist-toggle-read")?.addEventListener("click", () => {
            const pg = this.getActivePage();
            if (pg) { pg.unread = !pg.unread; this.render(); }
        });
        c.querySelector("#no-hist-authors")?.addEventListener("click", () => { s.authorsHidden = !s.authorsHidden; this.render(); });
        c.querySelector("#no-hist-versions")?.addEventListener("click", () => {
            const pg = this.getActivePage();
            s.modal = { type: "info", data: { title: "Verze stránek", message: `Stránka „${pg?.title || ""}“ má uloženou 1 předchozí verzi (20.10.2026 15:03 – Jana Testovací).` } };
            this.render();
        });

        // Ribbon Review
        c.querySelector("#no-rev-password")?.addEventListener("click", () => this.openPasswordModal(s.activeSectionId));
        c.querySelector("#no-rev-translate")?.addEventListener("click", () => {
            this.emitInfo("Překladač OneNote je připraven (Čeština ↔ Angličtina).");
        });

        // Ribbon View
        c.querySelector("#no-view-normal")?.addEventListener("click", () => { s.fullPageMode = false; this.render(); });
        c.querySelector("#no-view-full")?.addEventListener("click", () => { s.fullPageMode = true; this.render(); });
        c.querySelector("#no-view-color")?.addEventListener("click", (e) => { e.stopPropagation(); this.openPopover("pageColor", e.currentTarget); });
        c.querySelector("#no-view-rules")?.addEventListener("click", (e) => { e.stopPropagation(); this.openPopover("ruleLines", e.currentTarget); });
        c.querySelector("#no-view-hide-title")?.addEventListener("click", () => { s.hidePageTitle = !s.hidePageTitle; this.render(); });
        c.querySelector("#no-view-dark")?.addEventListener("click", () => { s.darkCanvas = !s.darkCanvas; this.render(); });
        c.querySelector("#no-zoom-in")?.addEventListener("click", () => { s.zoom = Math.min(175, s.zoom + 25); this.render(); });
        c.querySelector("#no-zoom-out")?.addEventListener("click", () => { s.zoom = Math.max(50, s.zoom - 25); this.render(); });
        c.querySelector("#no-zoom-100")?.addEventListener("click", () => { s.zoom = 100; this.render(); });
        c.querySelector("#no-zoom-select")?.addEventListener("change", (e) => { s.zoom = parseInt(e.target.value, 10) || 100; this.render(); });
        c.querySelector("#no-view-quicknote")?.addEventListener("click", () => { s.stickyOpen = true; this.render(); });

        // Ribbon Picture Format
        c.querySelectorAll("[data-no-img-action]").forEach(btn => {
            btn.addEventListener("click", () => {
                if (s.selectedImageId) this.runImageAction(btn.getAttribute("data-no-img-action"), s.selectedImageId);
            });
        });

        // Decorative buttons
        c.querySelectorAll("[data-no-deco]").forEach(btn => {
            btn.addEventListener("click", () => {
                this.emitInfo(`Příkaz „${btn.getAttribute("data-no-deco")}“ je v této ukázce pouze informativní.`);
            });
        });

        // Left pane
        c.querySelector("#no-hamburger-btn")?.addEventListener("click", () => {
            s.leftPaneCollapsed = !s.leftPaneCollapsed;
            this.render();
        });
        c.querySelector("#no-nb-toggle")?.addEventListener("click", () => {
            s.notebookExpanded = !s.notebookExpanded;
            this.render();
        });
        c.querySelector("#no-btn-add-section")?.addEventListener("click", () => this.createSection());
        c.querySelector("#no-pin-quick-notes")?.addEventListener("click", () => {
            const q = s.sections.find(sec => sec.id === "sec_quick");
            if (q) {
                this.syncCanvasFromDom();
                s.activeSectionId = q.id;
                s.activePageId = q.pages[0]?.id || null;
                this.render();
            }
        });

        c.querySelectorAll("[data-no-section]").forEach(el => {
            el.addEventListener("click", () => {
                const secId = el.getAttribute("data-no-section");
                const sec = this.getSectionById(secId);
                if (!sec || secId === s.activeSectionId) return;
                this.syncCanvasFromDom();
                s.historyBackStack.push({ sectionId: s.activeSectionId, pageId: s.activePageId });
                s.activeSectionId = sec.id;
                s.activePageId = sec.pages[0]?.id || null;
                s.selectedImageId = null;
                this.render();
            });
            el.addEventListener("contextmenu", (e) => {
                e.preventDefault(); e.stopPropagation();
                s.ctxMenu = {
                    open: true,
                    x: e.clientX,
                    y: e.clientY,
                    type: "section",
                    targetId: el.getAttribute("data-no-section"),
                    targetIndex: parseInt(el.getAttribute("data-no-section-index") || "0", 10),
                    submenu: null
                };
                this.render();
            });
        });

        // Pages pane
        c.querySelector("#no-btn-add-page")?.addEventListener("click", () => this.createPage());
        c.querySelector("#no-btn-sort")?.addEventListener("click", (e) => {
            e.stopPropagation();
            this.openPopover("sort", e.currentTarget);
        });
        c.querySelectorAll("[data-no-page]").forEach(el => {
            el.addEventListener("click", () => {
                const pgId = el.getAttribute("data-no-page");
                if (pgId === s.activePageId) return;
                this.syncCanvasFromDom();
                s.historyBackStack.push({ sectionId: s.activeSectionId, pageId: s.activePageId });
                s.activePageId = pgId;
                const sec = this.getActiveSection();
                const pg = this.getPageById(sec, pgId);
                if (pg) pg.unread = false;
                s.selectedImageId = null;
                this.render();
            });
            el.addEventListener("contextmenu", (e) => {
                e.preventDefault(); e.stopPropagation();
                s.ctxMenu = {
                    open: true,
                    x: e.clientX,
                    y: e.clientY,
                    type: "page",
                    targetId: el.getAttribute("data-no-page"),
                    targetIndex: parseInt(el.getAttribute("data-no-page-index") || "0", 10),
                    submenu: null
                };
                this.render();
            });
        });

        // Canvas search box
        const cSearch = c.querySelector("#no-canvas-search-input");
        cSearch?.addEventListener("input", () => {
            s.searchQuery = cSearch.value;
            s.searchResultsOpen = true;
            s.searchScopeOpen = false;
            if (s.searchQuery.trim().length >= 2 && (s.searchScope === "Všechny poznámkové bloky" || s.searchScope === "Tento oddíl")) {
                this.emitAction("search_notebooks");
            }
            this.render();
            const again = c.querySelector("#no-canvas-search-input");
            again?.focus();
            again?.setSelectionRange(again.value.length, again.value.length);
        });
        cSearch?.addEventListener("keydown", (e) => {
            if (e.key === "Enter" && s.searchQuery.trim()) {
                if (s.searchScope === "Všechny poznámkové bloky" || s.searchScope === "Tento oddíl") {
                    this.emitAction("search_notebooks");
                }
                s.searchResultsOpen = true;
                this.render();
            }
        });
        c.querySelector("#no-search-scope-btn")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.searchScopeOpen = !s.searchScopeOpen;
            s.searchResultsOpen = false;
            this.render();
        });
        c.querySelectorAll("[data-no-searchscope]").forEach(row => {
            row.addEventListener("click", (e) => {
                e.stopPropagation();
                const scope = row.getAttribute("data-no-searchscope");
                s.searchScope = scope;
                s.searchScopeOpen = false;
                if (s.searchQuery.trim()) s.searchResultsOpen = true;
                this.render();
                if (scope === "Všechny poznámkové bloky" || scope === "Tento oddíl") {
                    this.emitAction("search_notebooks");
                }
                this.emitInfo(`Rozsah hledání nastaven na: ${scope}`);
            });
        });
        c.querySelector("[data-no-set-default-scope]")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.searchScopeOpen = false;
            this.render();
            this.emitInfo(`„${s.searchScope}“ byl nastaven jako výchozí obor hledání.`);
        });

        c.querySelectorAll("[data-no-jump-sec]").forEach(item => {
            item.addEventListener("click", () => {
                this.syncCanvasFromDom();
                s.activeSectionId = item.getAttribute("data-no-jump-sec");
                s.activePageId = item.getAttribute("data-no-jump-pg");
                s.searchResultsOpen = false;
                s.titleSearchOpen = false;
                this.render();
            });
        });

        c.querySelector("#no-fullpage-toggle")?.addEventListener("click", () => {
            s.fullPageMode = !s.fullPageMode;
            this.render();
        });

        // Password unlock screen
        c.querySelector("#no-unlock-btn")?.addEventListener("click", () => {
            const val = c.querySelector("#no-unlock-input")?.value || "";
            const sec = this.getActiveSection();
            if (!val.trim()) {
                this.emitMistake("Zadejte heslo pro odemčení oddílu.");
                return;
            }
            if (sec && (val === sec.password || !sec.password)) {
                sec.locked = false;
                this.render();
                this.emitInfo(`Oddíl „${sec.name}“ byl odemčen.`);
            } else {
                this.emitMistake("Zadané heslo není správné.");
            }
        });

        // Live contenteditable persistence (NO render() on input!)
        const titleEl = c.querySelector("#no-canvas-title");
        titleEl?.addEventListener("input", () => {
            const pg = this.getActivePage();
            if (!pg) return;
            pg.title = titleEl.textContent || "";
            pg.updatedAt = Date.now();
            const card = c.querySelector(`.no-page-card[data-no-page="${pg.id}"] .no-page-card-title`);
            if (card) card.textContent = pg.title || "Nepojmenovaná stránka";
            const winTitle = c.querySelector("#no-window-title");
            if (winTitle) winTitle.textContent = `${pg.title || "Nepojmenovaná stránka"}  -  OneNote`;
        });

        const bodyEl = c.querySelector("#no-canvas-body");
        bodyEl?.addEventListener("input", () => {
            const pg = this.getActivePage();
            if (!pg) return;
            pg.content = bodyEl.innerHTML;
            pg.updatedAt = Date.now();
        });
        bodyEl?.addEventListener("change", (e) => {
            if (e.target.matches('input[type="checkbox"]')) {
                const row = e.target.closest(".no-task-row");
                if (row) row.classList.toggle("done", e.target.checked);
                if (e.target.checked) e.target.setAttribute("checked", "checked");
                else e.target.removeAttribute("checked");
                const pg = this.getActivePage();
                if (pg) pg.content = bodyEl.innerHTML;
            }
        });

        // Image selection & image context menu
        c.querySelectorAll(".no-image-frame").forEach(frame => {
            frame.addEventListener("click", (e) => {
                e.stopPropagation();
                s.selectedImageId = frame.getAttribute("data-no-img-id");
                s.activeRibbonTab = "pictureFormat";
                this.render();
            });
            frame.addEventListener("contextmenu", (e) => {
                e.preventDefault(); e.stopPropagation();
                const imgId = frame.getAttribute("data-no-img-id");
                s.selectedImageId = imgId;
                s.ctxMenu = { open: true, x: e.clientX, y: e.clientY, type: "image", targetId: imgId, targetIndex: -1, submenu: null };
                this.render();
            });
        });

        // Canvas click deselects image; right-click opens Canvas menu
        c.querySelector("#no-main-canvas")?.addEventListener("click", (e) => {
            if (s.selectedImageId && !e.target.closest(".no-image-frame")) {
                this.syncCanvasFromDom();
                s.selectedImageId = null;
                if (s.activeRibbonTab === "pictureFormat") s.activeRibbonTab = "home";
                this.render();
            }
        });
        c.querySelector("#no-main-canvas")?.addEventListener("contextmenu", (e) => {
            if (e.target.closest(".no-image-frame")) return;
            e.preventDefault(); e.stopPropagation();
            this.syncCanvasFromDom();
            s.ctxMenu = { open: true, x: e.clientX, y: e.clientY, type: "canvas", targetId: s.activePageId, targetIndex: -1, submenu: null };
            this.render();
        });

        // Sticky Notes events
        c.querySelector("#no-sticky-close")?.addEventListener("click", () => { s.stickyOpen = false; this.render(); });
        c.querySelector("#no-sticky-add")?.addEventListener("click", () => {
            const colors = ["#fff4a3", "#d7f0d2", "#f9d6e4", "#d6eaf8"];
            s.stickyNotes.unshift({ id: this.nextId("st"), color: colors[s.stickyNotes.length % colors.length], text: "" });
            this.render();
        });
        c.querySelectorAll("[data-no-sticky-del]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-no-sticky-del");
                s.stickyNotes = s.stickyNotes.filter(n => n.id !== id);
                this.render();
            });
        });
        c.querySelectorAll("[data-no-sticky-edit]").forEach(ta => {
            ta.addEventListener("input", () => {
                const note = s.stickyNotes.find(n => n.id === ta.getAttribute("data-no-sticky-edit"));
                if (note) note.text = ta.value;
            });
        });

        // Backstage events
        c.querySelector("#no-bs-back-btn")?.addEventListener("click", () => { s.backstageOpen = false; this.render(); });
        c.querySelectorAll("[data-no-bstab]").forEach(el => {
            el.addEventListener("click", () => {
                s.backstageTab = el.getAttribute("data-no-bstab");
                s.bsSettingsOpen = false;
                this.render();
            });
        });
        c.querySelector("#no-bs-settings-btn")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.bsSettingsOpen = !s.bsSettingsOpen;
            this.render();
        });
        c.querySelectorAll("[data-no-bs-setting]").forEach(el => {
            el.addEventListener("click", () => {
                const act = el.getAttribute("data-no-bs-setting");
                s.bsSettingsOpen = false;
                if (act === "teams_pin") {
                    s.backstageOpen = false;
                    this.render();
                    this.emitTeamsAction("teams_channel_pin");
                    this.emitInfo("Poznámkový blok byl připnut do kanálu MS Teams.");
                } else {
                    this.render();
                    this.emitInfo(`Nastavení „${act}“ bylo zobrazeno.`);
                }
            });
        });
        c.querySelector("#no-bs-share-link")?.addEventListener("click", () => this.openShareModal());
        c.querySelector("#no-bs-share-action")?.addEventListener("click", () => this.openShareModal());
        c.querySelector("#no-bs-copy-link")?.addEventListener("click", () => {
            s.backstageOpen = false;
            this.render();
            this.emitAction("share_notebook");
            this.emitInfo("Odkaz pro sdílení poznámkového bloku byl zkopírován.");
        });
        c.querySelector("#no-bs-view-nb")?.addEventListener("click", () => { s.backstageOpen = false; this.render(); });
        c.querySelector("#no-bs-sync-btn")?.addEventListener("click", () => {
            s.modal = { type: "info", data: { title: "Stav synchronizace", message: "Poznámkový blok „Projekt Testovací firma“ je úspěšně synchronizován s OneDrive / SharePoint (naposledy právě teď)." } };
            this.render();
        });
        c.querySelector("#no-bs-backups-btn")?.addEventListener("click", () => {
            this.emitInfo("Složka záloh OneNote obsahuje 3 automatické body obnovení.");
        });
        c.querySelector("#no-bs-teams-link")?.addEventListener("click", () => {
            s.backstageOpen = false;
            this.render();
            this.emitTeamsAction("teams_channel_pin");
            this.emitInfo("Poznámkový blok byl připnut do kanálu MS Teams.");
        });
        c.querySelector("#no-bs-teams-action")?.addEventListener("click", () => {
            s.backstageOpen = false;
            this.render();
            this.emitTeamsAction("teams_integration");
            this.emitInfo("Poznámkový blok byl propojen s kanálem v Microsoft Teams.");
        });
        c.querySelector("#no-bs-send-outlook")?.addEventListener("click", () => {
            s.backstageOpen = false;
            this.render();
            this.emitAction("outlook_integration");
            this.emitInfo("Stránka OneNotu byla odeslána e-mailem přes Microsoft Outlook.");
        });

        // Popover events
        c.querySelectorAll("[data-no-share-opt]").forEach(el => {
            el.addEventListener("click", () => {
                const opt = el.getAttribute("data-no-share-opt");
                s.popover = null;
                if (opt === "dialog") this.openShareModal();
                else if (opt === "copy") {
                    this.render();
                    this.emitAction("share_notebook");
                    this.emitInfo("Odkaz ke sdílení poznámkového bloku byl zkopírován.");
                } else if (opt === "teams") {
                    this.render();
                    this.emitTeamsAction("teams_integration");
                    this.emitInfo("Poznámkový blok byl nasdílen do kanálu MS Teams.");
                }
            });
        });
        c.querySelectorAll("[data-no-sort-mode]").forEach(el => {
            el.addEventListener("click", () => {
                s.sortMode = el.getAttribute("data-no-sort-mode");
                s.popover = null;
                this.render();
            });
        });
        c.querySelectorAll("[data-no-meeting-idx]").forEach(el => {
            const meetings = [
                { title: "Ranní stand-up týmu", date: "úterý 20. října 2026, 09:00–09:30", location: "Teams – Denní porady", attendees: ["Jana Testovací", "Petr Novák"] },
                { title: "Revize projektu Firma Příklad", date: "úterý 20. října 2026, 13:00–14:00", location: "Zasedací místnost B2", attendees: ["Jana Testovací", "Eva Dvořáková", "Tomáš Svoboda"] },
                { title: "Plánování sprintu", date: "úterý 20. října 2026, 15:30–16:30", location: "Microsoft Teams", attendees: ["Jana Testovací", "Petr Novák", "Eva Dvořáková"] }
            ];
            el.addEventListener("click", () => {
                s.popover = null;
                this.insertMeetingTemplate(meetings[parseInt(el.getAttribute("data-no-meeting-idx"), 10)]);
            });
        });
        c.querySelectorAll("[data-no-template]").forEach(el => {
            el.addEventListener("click", () => {
                const tpl = el.getAttribute("data-no-template");
                s.popover = null;
                if (tpl === "meeting") this.insertMeetingTemplate();
                else if (tpl === "project") {
                    this.appendToCanvas(`<div class="no-meeting-card"><h4>📋 Přehled projektu</h4><p style="margin:4px 0;"><strong>Cíl:</strong> Digitalizace poznámek týmu</p><p style="margin:4px 0;"><strong>Milníky:</strong> Příprava • Testování • Nasazení</p></div><p></p>`);
                    this.emitAction("meeting_templates");
                    this.emitInfo("Šablona stránky byla vložena.");
                } else {
                    this.insertTaskRow("Úkol 1");
                    this.insertTaskRow("Úkol 2");
                    this.emitAction("meeting_templates");
                }
            });
        });
        c.querySelectorAll("[data-no-otask]").forEach(el => {
            el.addEventListener("click", () => {
                const due = el.getAttribute("data-no-otask");
                s.popover = null;
                this.appendToCanvas(`<p>🚩 <span>Úkol Outlooku (${this.escapeHtml(due)})</span></p>`);
                this.emitAction("outlook_integration");
                this.emitInfo(`Úkol Outlooku s termínem „${due}“ byl vytvořen.`);
            });
        });
        c.querySelectorAll("[data-no-page-color]").forEach(el => {
            el.addEventListener("click", () => {
                s.pageColor = el.getAttribute("data-no-page-color");
                s.darkCanvas = false;
                s.popover = null;
                this.render();
            });
        });
        c.querySelectorAll("[data-no-rule]").forEach(el => {
            el.addEventListener("click", () => {
                s.ruleStyle = el.getAttribute("data-no-rule");
                s.popover = null;
                this.render();
            });
        });

        // Mini-toolbar events
        c.querySelectorAll("[data-no-mini]").forEach(btn => {
            btn.addEventListener("click", (e) => {
                e.stopPropagation();
                const cmd = btn.getAttribute("data-no-mini");
                s.ctxMenu.open = false;
                if (cmd === "todo") {
                    this.insertTaskRow();
                    this.emitAction("organize_tasks");
                } else if (cmd === "important") {
                    this.appendToCanvas(`<p>⭐ <strong>Důležité</strong></p>`);
                } else if (cmd === "flag") {
                    this.appendToCanvas(`<p>🚩 <span>Úkol Outlooku (Dnes)</span></p>`);
                    this.emitAction("outlook_integration");
                } else if (cmd === "highlight") {
                    this.render();
                    this.applyFormatCommand("hiliteColor", "#fff100");
                    this.emitAction("format_text_link");
                } else if (cmd === "foreColor") {
                    this.render();
                    this.applyFormatCommand("foreColor", "#7719aa");
                    this.emitAction("format_text_link");
                } else if (cmd === "bullets") {
                    this.render();
                    this.applyFormatCommand("insertUnorderedList");
                } else if (cmd === "numbers") {
                    this.render();
                    this.applyFormatCommand("insertOrderedList");
                } else if (cmd === "clear") {
                    this.render();
                    this.applyFormatCommand("removeFormat");
                } else {
                    this.render();
                    this.applyFormatCommand(cmd);
                    if (["bold", "italic", "underline"].includes(cmd)) this.emitAction("format_text_link");
                }
            });
        });
        c.querySelector("[data-no-mini-font]")?.addEventListener("change", (e) => { this.applyFormatCommand("fontName", e.target.value); });
        c.querySelector("[data-no-mini-size]")?.addEventListener("change", (e) => { this.applyFormatCommand("fontSize", e.target.value); });

        // Context menu submenu hover
        c.querySelectorAll("[data-no-ctx-submenu]").forEach(row => {
            row.addEventListener("mouseenter", () => {
                const sub = row.getAttribute("data-no-ctx-submenu");
                if (s.ctxMenu.submenu !== sub) {
                    s.ctxMenu.submenu = sub;
                    this.render();
                }
            });
        });

        // Section color submenu item
        c.querySelectorAll("[data-no-sec-color]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const sec = this.getSectionById(s.ctxMenu.targetId);
                if (sec) sec.color = el.getAttribute("data-no-sec-color");
                s.ctxMenu.open = false;
                s.ctxMenu.submenu = null;
                this.render();
            });
        });

        // Image rotate submenu item
        c.querySelectorAll("[data-no-img-rot]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const imgId = s.ctxMenu.targetId;
                const deg = parseInt(el.getAttribute("data-no-img-rot"), 10);
                s.ctxMenu.open = false;
                s.ctxMenu.submenu = null;
                this.runImageAction("rotate", imgId, deg);
            });
        });

        // Context menu actions
        c.querySelectorAll("[data-no-ctxaction]").forEach(act => {
            act.addEventListener("click", (e) => {
                e.stopPropagation();
                const type = act.getAttribute("data-no-ctxaction");
                const targetId = s.ctxMenu.targetId;
                const targetSec = this.getActiveSection();
                s.ctxMenu.open = false;
                s.ctxMenu.submenu = null;

                // Canvas actions
                if (type === "link") { this.openLinkModal(); return; }
                if (type === "copilot_add") {
                    this.render();
                    this.emitTeamsAction("teams_integration");
                    this.emitInfo("Obsah byl přidán do nového zápisníku Copilota.");
                    return;
                }
                if (type === "table_2x2") { this.insertTable(2, 2); return; }
                if (type === "table_3x3") { this.insertTable(3, 3); return; }
                if (type === "table_4x3") { this.insertTable(4, 3); return; }
                if (type === "copy_para_link" || type === "translate" || type === "contact_card") {
                    this.render();
                    this.emitInfo(`Akce „${act.textContent.trim()}“ byla provedena.`);
                    return;
                }
                if (type === "cut" || type === "copy") {
                    s.clipboardText = window.getSelection?.()?.toString() || "";
                    this.render();
                    this.emitInfo(type === "cut" ? "Výběr byl vyjmut." : "Výběr byl zkopírován.");
                    return;
                }
                if (type === "paste_keep" || type === "paste_merge" || type === "paste_text") {
                    if (s.clipboardText) this.appendToCanvas(`<p>${this.escapeHtml(s.clipboardText)}</p>`);
                    else this.render();
                    return;
                }

                // Section actions
                if (type === "new_sec") { this.createSection(); return; }
                if (type === "sec_rename") {
                    const sec = this.getSectionById(targetId);
                    if (sec) this.openRenameModal("section", sec.id, sec.name);
                    return;
                }
                if (type === "sec_delete") {
                    if (s.sections.length <= 1) {
                        this.render();
                        this.emitMistake("Nelze odstranit poslední oddíl v poznámkovém bloku.");
                        return;
                    }
                    s.sections = s.sections.filter(sec => sec.id !== targetId);
                    if (s.activeSectionId === targetId) {
                        s.activeSectionId = s.sections[0].id;
                        s.activePageId = s.sections[0].pages[0]?.id || null;
                    }
                    this.render();
                    return;
                }
                if (type === "sec_protect") { this.openPasswordModal(targetId); return; }
                if (type === "sec_up" || type === "sec_down") {
                    const idx = s.sections.findIndex(sec => sec.id === targetId);
                    const swap = type === "sec_up" ? idx - 1 : idx + 1;
                    if (idx >= 0 && swap >= 0 && swap < s.sections.length) {
                        const tmp = s.sections[idx];
                        s.sections[idx] = s.sections[swap];
                        s.sections[swap] = tmp;
                    }
                    this.render();
                    return;
                }
                if (type.startsWith("sec_")) {
                    this.render();
                    this.emitInfo(`Akce „${act.textContent.trim()}“ byla provedena.`);
                    return;
                }

                // Page actions
                if (targetSec) {
                    const pIdx = targetSec.pages.findIndex(p => p.id === targetId);
                    const targetPg = pIdx >= 0 ? targetSec.pages[pIdx] : null;
                    if (type === "page_new") { this.createPage("Nepojmenovaná stránka", pIdx); return; }
                    if (type === "page_rename" && targetPg) { this.openRenameModal("page", targetPg.id, targetPg.title); return; }
                    if (type === "page_delete" && targetPg) {
                        if (targetSec.pages.length <= 1) {
                            this.render();
                            this.emitMistake("Oddíl musí obsahovat alespoň jednu stránku.");
                            return;
                        }
                        targetSec.pages.splice(pIdx, 1);
                        if (s.activePageId === targetId) s.activePageId = targetSec.pages[0]?.id || null;
                        this.render();
                        return;
                    }
                    if ((type === "page_copy" || type === "page_cut") && targetPg) {
                        s.clipboardPage = { ...targetPg, id: null };
                        if (type === "page_cut" && targetSec.pages.length > 1) {
                            targetSec.pages.splice(pIdx, 1);
                            s.activePageId = targetSec.pages[0]?.id || null;
                        }
                        this.render();
                        this.emitInfo(`Stránka „${targetPg.title}“ byla ${type === "page_cut" ? "vyjmuta" : "zkopírována"}.`);
                        return;
                    }
                    if (type === "page_paste" && s.clipboardPage) {
                        const newId = this.nextId("pg");
                        targetSec.pages.splice(Math.max(0, pIdx + 1), 0, { ...s.clipboardPage, id: newId, title: `${s.clipboardPage.title} (kopie)` });
                        s.activePageId = newId;
                        this.render();
                        return;
                    }
                    if (type === "page_subpage" && targetPg) { targetPg.isSubpage = true; this.render(); return; }
                    if (type === "page_promote" && targetPg) { targetPg.isSubpage = false; this.render(); return; }
                    if (type === "page_unread" && targetPg) { targetPg.unread = !targetPg.unread; this.render(); return; }
                    if ((type === "page_up" || type === "page_down") && pIdx >= 0) {
                        const swap = type === "page_up" ? pIdx - 1 : pIdx + 1;
                        if (swap >= 0 && swap < targetSec.pages.length) {
                            const tmp = targetSec.pages[pIdx];
                            targetSec.pages[pIdx] = targetSec.pages[swap];
                            targetSec.pages[swap] = tmp;
                        }
                        this.render();
                        return;
                    }
                    if (type === "pane_wider") { s.pagesPaneWidth = Math.min(300, s.pagesPaneWidth + 24); this.render(); return; }
                    if (type === "pane_narrower") { s.pagesPaneWidth = Math.max(145, s.pagesPaneWidth - 24); this.render(); return; }
                    if (type === "page_versions" && targetPg) {
                        s.modal = { type: "info", data: { title: "Verze stránky", message: `Stránka „${targetPg.title}“: poslední úprava 20.10.2026 15:03 (Jana Testovací).` } };
                        this.render();
                        return;
                    }
                }

                // Image actions
                if (type.startsWith("img_")) {
                    this.runImageAction(type.replace("img_", ""), targetId);
                    return;
                }

                this.render();
                this.emitInfo(`Akce „${act.textContent.trim()}“ byla provedena.`);
            });
        });

        // Modal events
        const closeModal = () => { s.modal = null; this.render(); };
        c.querySelector("#no-modal-close")?.addEventListener("click", closeModal);
        c.querySelector("#no-modal-cancel")?.addEventListener("click", closeModal);
        c.querySelector("#no-modal-backdrop")?.addEventListener("click", (e) => {
            if (e.target.id === "no-modal-backdrop") closeModal();
        });

        c.querySelector("#no-link-submit")?.addEventListener("click", () => {
            const text = (c.querySelector("#no-link-text")?.value || "").trim();
            const rawUrl = (c.querySelector("#no-link-url")?.value || "").trim();
            const safe = this.safeUrl(rawUrl);
            if (!safe) {
                this.emitMistake("Zadejte prosím platnou adresu odkazu (URL).");
                return;
            }
            const label = text || safe;
            s.modal = null;
            this.appendToCanvas(`<p><a href="${this.escapeHtml(safe)}" target="_blank" rel="noopener noreferrer">${this.escapeHtml(label)}</a></p>`);
            this.emitAction("format_text_link");
            this.emitInfo(`Odkaz „${label}“ byl vložen na stránku.`);
        });

        c.querySelector("#no-share-submit")?.addEventListener("click", () => {
            const email = (c.querySelector("#no-share-email")?.value || "").trim();
            if (!email || !email.includes("@")) {
                this.emitMistake("Zadejte prosím platnou e-mailovou adresu příjemce.");
                return;
            }
            s.modal = null;
            this.render();
            this.emitAction("share_notebook");
            this.emitInfo(`Pozvánka ke sdílení byla odeslána na ${email}.`);
        });
        c.querySelector("#no-share-copy-btn")?.addEventListener("click", () => {
            s.modal = null;
            this.render();
            this.emitAction("share_notebook");
            this.emitInfo("Odkaz ke sdílení poznámkového bloku byl zkopírován.");
        });
        c.querySelector("#no-share-teams-btn")?.addEventListener("click", () => {
            s.modal = null;
            this.render();
            this.emitTeamsAction("teams_integration");
            this.emitInfo("Poznámkový blok byl nasdílen do kanálu MS Teams.");
        });

        c.querySelector("#no-pw-submit")?.addEventListener("click", () => {
            const pw = (c.querySelector("#no-pw-input")?.value || "").trim();
            if (!pw) {
                this.emitMistake("Heslo nesmí být prázdné.");
                return;
            }
            const sec = this.getSectionById(s.modal.data.sectionId);
            if (sec) {
                if (s.modal.data.mode === "remove") {
                    if (pw !== sec.password) {
                        this.emitMistake("Zadané heslo nesouhlasí.");
                        return;
                    }
                    sec.passwordProtected = false;
                    sec.locked = false;
                    sec.password = "";
                } else {
                    sec.passwordProtected = true;
                    sec.locked = true;
                    sec.password = pw;
                }
            }
            s.modal = null;
            this.render();
        });

        c.querySelector("#no-rename-submit")?.addEventListener("click", () => {
            const nextName = (c.querySelector("#no-rename-input")?.value || "").trim();
            if (!nextName) {
                this.emitMistake("Název nesmí být prázdný.");
                return;
            }
            if (s.modal.data.kind === "section") {
                const sec = this.getSectionById(s.modal.data.id);
                if (sec) sec.name = nextName;
            } else {
                const sec = this.getActiveSection();
                const pg = this.getPageById(sec, s.modal.data.id);
                if (pg) pg.title = nextName;
            }
            s.modal = null;
            this.render();
        });

        c.querySelector("#no-alt-submit")?.addEventListener("click", () => {
            const alt = (c.querySelector("#no-alt-input")?.value || "").trim();
            const imageId = s.modal.data.imageId;
            s.modal = null;
            this.render();
            const bodyEl2 = c.querySelector("#no-canvas-body");
            const frame = bodyEl2?.querySelector(`[data-no-img-id="${imageId}"]`);
            if (frame) {
                frame.setAttribute("data-alt", alt);
                const pg = this.getActivePage();
                if (pg) pg.content = bodyEl2.innerHTML;
            }
            this.emitInfo("Alternativní text obrázku byl uložen.");
        });
    }
};
