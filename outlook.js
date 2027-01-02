/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT OUTLOOK (outlook.js) – 1:1 DESKTOP REPLIKA
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

window.SandboxModules.outlook = {
    state: null,
    container: null,
    callbacks: null,
    mission: null,
    _docClickHandler: null,
    _docKeyHandler: null,

    // Bezpečný převod HTML speciálních znaků pro uživatelské vstupy
    escapeHtml(value) {
        return String(value ?? "").replace(/[&<>"']/g, ch => ({
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        }[ch]));
    },

    // Sada ostrých inline Fluent SVG ikon
    svg(path, size = 16, color = "currentColor", extra = "") {
        return `<span class="ol-ico" style="color:${color};"><svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round" ${extra}>${path}</svg></span>`;
    },

    get icon() {
        const s = (p, sz = 16, c = "currentColor", e = "") => this.svg(p, sz, c, e);
        return {
            mail: (sz = 16, c = "currentColor") => s('<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M3 7l9 6 9-6"/>', sz, c),
            mailUnread: (sz = 16, c = "#0078d4") => s('<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M3 7l9 6 9-6"/><circle cx="19" cy="6" r="2.5" fill="#0078d4" stroke="#fff"/>', sz, c),
            mailNew: (sz = 22, c = "#107c10") => s('<rect x="2" y="6" width="16" height="12" rx="1.5" stroke="#0078d4"/><path d="M2 8l8 5 8-5" stroke="#0078d4"/><circle cx="18.5" cy="6.5" r="4" fill="#107c10" stroke="#fff"/><path d="M18.5 4.5v4M16.5 6.5h4" stroke="#fff" stroke-width="1.8"/>', sz, c),
            newItems: (sz = 22, c = "#323130") => s('<rect x="4" y="4" width="16" height="16" rx="1.5"/><path d="M8 9h8M8 13h6M8 17h4"/>', sz, c),
            sync: (sz = 16, c = "currentColor") => s('<path d="M21 12a9 9 0 11-2.64-6.36"/><path d="M21 4v5h-5"/>', sz, c),
            undo: (sz = 16, c = "currentColor") => s('<path d="M9 14L4 9l5-5"/><path d="M20 20v-7a4 4 0 00-4-4H4"/>', sz, c),
            save: (sz = 16, c = "currentColor") => s('<path d="M19 21H5a2 2 0 01-2-2V5a2 2 0 012-2h11l5 5v11a2 2 0 01-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>', sz, c),
            search: (sz = 14, c = "#005a9e") => s('<circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/>', sz, c),
            bell: (sz = 16, c = "currentColor") => s('<path d="M18 8A6 6 0 006 8c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.73 21a2 2 0 01-3.46 0"/>', sz, c),
            help: (sz = 16, c = "currentColor") => s('<circle cx="12" cy="12" r="9"/><path d="M9.09 9a3 3 0 015.83 1c0 2-3 2-3 4"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/>', sz, c),
            trash: (sz = 16, c = "#323130") => s('<path d="M3 6h18M8 6V4h8v2M6 6v14h12V6"/>', sz, c),
            archive: (sz = 16, c = "#107c10") => s('<rect x="3" y="4" width="18" height="4" rx="0.5"/><path d="M5 8v12h14V8M10 12h4"/>', sz, c),
            reply: (sz = 15, c = "#7719aa") => s('<path d="M9 17l-5-5 5-5"/><path d="M20 18v-2a4 4 0 00-4-4H4"/>', sz, c),
            replyAll: (sz = 15, c = "#7719aa") => s('<path d="M7 17l-5-5 5-5M12 17l-5-5 5-5"/><path d="M22 18v-2a4 4 0 00-4-4H7"/>', sz, c),
            forward: (sz = 15, c = "#0078d4") => s('<path d="M15 17l5-5-5-5"/><path d="M4 18v-2a4 4 0 014-4h12"/>', sz, c),
            teams: (sz = 20, c = "#464eb8") => s('<rect x="3" y="6" width="12" height="12" rx="2" fill="#464eb8" stroke="#464eb8"/><path d="M7 10h4M9 10v4" stroke="#fff" stroke-width="1.8"/><circle cx="17.5" cy="9" r="2.2"/><path d="M15.5 17.5h5v-2.8a2 2 0 00-2-2h-1.2"/>', sz, c),
            bolt: (sz = 20, c = "#eaa300") => `<span class="ol-ico"><svg width="${sz}" height="${sz}" viewBox="0 0 24 24" fill="#eaa300" stroke="#b87400" stroke-width="1.3"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></svg></span>`,
            folder: (sz = 16, c = "#0078d4") => s('<path d="M3 7h7l2 2h9v10a1 1 0 01-1 1H4a1 1 0 01-1-1V7z"/>', sz, c),
            folderMove: (sz = 18, c = "#0078d4") => s('<path d="M3 7h6l2 2h9v9a1 1 0 01-1 1H4a1 1 0 01-1-1V7z"/><path d="M10 14h6M13 11l3 3-3 3"/>', sz, c),
            flag: (sz = 15, c = "#d13438") => s('<path d="M5 3v18"/><path d="M5 4h12l-2.5 4L17 12H5" fill="#fde7e9"/>', sz, c),
            flagDone: (sz = 15, c = "#107c10") => s('<path d="M20 6L9 17l-5-5" stroke-width="2.4"/>', sz, c),
            tag: (sz = 16, c = "#0078d4") => s('<path d="M20.59 13.41l-7.17 7.17a2 2 0 01-2.83 0L2 12V2h10l8.59 8.59a2 2 0 010 2.82z"/><circle cx="7" cy="7" r="1.2" fill="currentColor"/>', sz, c),
            catGrid: (sz = 15, c = "#323130") => `<span class="ol-ico"><svg width="${sz}" height="${sz}" viewBox="0 0 16 16"><rect x="1" y="1" width="6" height="6" fill="#e85c5c"/><rect x="9" y="1" width="6" height="6" fill="#3a96dd"/><rect x="1" y="9" width="6" height="6" fill="#47b869"/><rect x="9" y="9" width="6" height="6" fill="#fae34c"/></svg></span>`,
            rules: (sz = 15, c = "#0078d4") => s('<rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M7 9h10M7 13h6M7 17h4"/>', sz, c),
            ignore: (sz = 15, c = "#a4262c") => s('<circle cx="12" cy="12" r="9"/><path d="M5.6 5.6l12.8 12.8"/>', sz, c),
            junk: (sz = 15, c = "#a4262c") => s('<circle cx="9" cy="7" r="3.5"/><path d="M2 20v-1a5 5 0 015-5h4"/><path d="M16 14l5 5M21 14l-5 5"/>', sz, c),
            broom: (sz = 15, c = "#323130") => s('<path d="M19 4l-7 7"/><path d="M5 19l4-8 6 6-8 4z"/>', sz, c),
            copy: (sz = 15, c = "#323130") => s('<rect x="9" y="9" width="12" height="12" rx="1.5"/><path d="M5 15H4a2 2 0 01-2-2V4a2 2 0 012-2h9a2 2 0 012 2v1"/>', sz, c),
            cut: (sz = 15, c = "#323130") => s('<circle cx="6" cy="6" r="2.5"/><circle cx="6" cy="18" r="2.5"/><path d="M20 4L8.12 15.88M14.47 14.48L20 20M8.12 8.12L12 12"/>', sz, c),
            paste: (sz = 20, c = "#ca5010") => s('<rect x="5" y="4" width="14" height="17" rx="1.5"/><path d="M9 2h6v4H9z"/><path d="M9 11h6M9 15h4"/>', sz, c),
            print: (sz = 15, c = "#323130") => s('<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 01-2-2v-5a2 2 0 012-2h16a2 2 0 012 2v5a2 2 0 01-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>', sz, c),
            onenote: (sz = 16, c = "#7719aa") => `<span class="ol-ico"><svg width="${sz}" height="${sz}" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3" fill="#7719aa"/><path d="M8 17V7l8 10V7" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg></span>`,
            filter: (sz = 14, c = "#0078d4") => s('<polygon points="3 4 21 4 14 12.5 14 19 10 21 10 12.5 3 4"/>', sz, c),
            book: (sz = 14, c = "#323130") => s('<path d="M4 19.5A2.5 2.5 0 016.5 17H20"/><path d="M6.5 2H20v20H6.5A2.5 2.5 0 014 19.5v-15A2.5 2.5 0 016.5 2z"/>', sz, c),
            users: (sz = 15, c = "#0078d4") => s('<circle cx="9" cy="8" r="3.5"/><path d="M2 20v-1a5 5 0 015-5h4a5 5 0 015 5v1"/><circle cx="17" cy="9" r="2.5"/><path d="M17 14a4 4 0 014 4v2"/>', sz, c),
            speaker: (sz = 20, c = "#323130") => s('<path d="M4 17l5-10 5 10M6 13.5h6"/><path d="M17 9a4 4 0 010 6M20 6a8 8 0 010 12"/>', sz, c),
            translate: (sz = 20, c = "#0078d4") => s('<path d="M4 5h8M8 3v2M5 5c0 4 2.5 7 5.5 8.5M12 19l4-9 4 9M13.5 16h5"/>', sz, c),
            attach: (sz = 16, c = "#323130") => s('<path d="M21.44 11.05l-9.19 9.19a6 6 0 01-8.49-8.49l9.19-9.19a4 4 0 015.66 5.66l-9.2 9.19a2 2 0 01-2.83-2.83l8.49-8.48"/>', sz, c),
            link: (sz = 14, c = "#0078d4") => s('<path d="M10 13a5 5 0 007.54.54l3-3a5 5 0 00-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 00-7.54-.54l-3 3a5 5 0 007.07 7.07l1.71-1.71"/>', sz, c),
            signature: (sz = 14, c = "#0078d4") => s('<path d="M3 17c2-4 4-4 5 0s2 3 4-1 3-2 4 1h5"/><path d="M14 4l6 6-7 7-4 1 1-4z"/>', sz, c),
            loop: (sz = 20, c = "#464eb8") => s('<path d="M12 3a9 9 0 11-9 9h4a5 5 0 105-5V3z"/><path d="M3 12V3h9"/>', sz, c),
            mic: (sz = 20, c = "#0078d4") => s('<rect x="9" y="3" width="6" height="11" rx="3"/><path d="M19 10v2a7 7 0 01-14 0v-2M12 19v3M8 22h8"/>', sz, c),
            apps: (sz = 20, c = "#0078d4") => s('<rect x="4" y="4" width="6" height="6" rx="1"/><rect x="14" y="4" width="6" height="6" rx="1"/><rect x="4" y="14" width="6" height="6" rx="1"/><rect x="14" y="14" width="6" height="6" rx="1"/>', sz, c),
            shield: (sz = 18, c = "#0078d4") => s('<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>', sz, c),
            editor: (sz = 20, c = "#0078d4") => s('<path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 013 3L7 19l-4 1 1-4L16.5 3.5z"/>', sz, c),
            reader: (sz = 20, c = "#323130") => s('<path d="M2 5a2 2 0 012-2h6a2 2 0 012 2v15a2 2 0 00-2-2H4a2 2 0 00-2 2z"/><path d="M22 5a2 2 0 00-2-2h-6a2 2 0 00-2 2v15a2 2 0 012-2h6a2 2 0 012 2z"/>', sz, c),
            templates: (sz = 20, c = "#0078d4") => s('<rect x="4" y="3" width="16" height="18" rx="1.5"/><path d="M8 8h8M8 12h8M8 16h5"/><rect x="4" y="3" width="16" height="3.5" fill="#0078d4"/>', sz, c),
            bulb: (sz = 14, c = "#605e5c") => s('<path d="M9 18h6M10 22h4M12 2a7 7 0 00-4 12.7V17h8v-2.3A7 7 0 0012 2z"/>', sz, c),
            copilot: (sz = 16) => `<span class="ol-ico"><svg width="${sz}" height="${sz}" viewBox="0 0 24 24"><defs><linearGradient id="olCp1" x1="0" y1="1" x2="1" y2="0"><stop offset="0%" stop-color="#0ea5e9"/><stop offset="50%" stop-color="#a855f7"/><stop offset="100%" stop-color="#f59e0b"/></linearGradient></defs><path d="M12 3l2.4 5.9L20.5 11l-6.1 2.2L12 19.5l-2.4-6.3L3.5 11l6.1-2.1z" fill="url(#olCp1)"/></svg></span>`,
            calendar: (sz = 16, c = "#0078d4") => s('<rect x="3" y="4" width="18" height="17" rx="1.5"/><path d="M16 2v4M8 2v4M3 9h18"/>', sz, c),
            clock: (sz = 14, c = "#107c10") => s('<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>', sz, c),
            room: (sz = 15, c = "currentColor") => s('<path d="M5 21V5a2 2 0 012-2h10a2 2 0 012 2v16"/><path d="M3 21h18"/><circle cx="14.5" cy="12" r="1" fill="currentColor"/>', sz, c),
            repeat: (sz = 18, c = "#323130") => s('<path d="M17 1l4 4-4 4"/><path d="M3 11V9a4 4 0 014-4h14"/><path d="M7 23l-4-4 4-4"/><path d="M21 13v2a4 4 0 01-4 4H3"/>', sz, c),
            lock: (sz = 20, c = "#323130") => s('<rect x="5" y="11" width="14" height="10" rx="1.5"/><path d="M8 11V7a4 4 0 018 0v4"/>', sz, c),
            settings: (sz = 16, c = "#323130") => s('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 00.33 1.82l.06.06a2 2 0 01-2.83 2.83l-.06-.06a1.65 1.65 0 00-1.82-.33 1.65 1.65 0 00-1 1.51V21a2 2 0 01-4 0v-.09a1.65 1.65 0 00-1-1.51 1.65 1.65 0 00-1.82.33l-.06.06a2 2 0 01-2.83-2.83l.06-.06a1.65 1.65 0 00.33-1.82 1.65 1.65 0 00-1.51-1H3a2 2 0 010-4h.09a1.65 1.65 0 001.51-1 1.65 1.65 0 00-.33-1.82l-.06-.06a2 2 0 012.83-2.83l.06.06a1.65 1.65 0 001.82.33H9a1.65 1.65 0 001-1.51V3a2 2 0 014 0v.09a1.65 1.65 0 001 1.51 1.65 1.65 0 001.82-.33l.06-.06a2 2 0 012.83 2.83l-.06.06a1.65 1.65 0 00-.33 1.82V9a1.65 1.65 0 001.51 1H21a2 2 0 010 4h-.09a1.65 1.65 0 00-1.51 1z"/>', sz, c),
            info: (sz = 15, c = "#0078d4") => s('<circle cx="12" cy="12" r="9"/><path d="M12 16v-4M12 8h.01"/>', sz, c),
            home: (sz = 13, c = "#605e5c") => s('<path d="M3 10.5L12 3l9 7.5"/><path d="M5 10v10h14V10"/>', sz, c),
            office: (sz = 13, c = "#0078d4") => s('<rect x="4" y="3" width="16" height="18" rx="1"/><path d="M8 7h2M14 7h2M8 11h2M14 11h2M10 21v-5h4v5"/>', sz, c),
            check: (sz = 15, c = "#107c10") => s('<path d="M20 6L9 17l-5-5" stroke-width="2.2"/>', sz, c),
            alert: (sz = 14, c = "#d13438") => s('<path d="M12 5v9"/><circle cx="12" cy="18" r="0.8" fill="currentColor"/>', sz, c),
            lowPrio: (sz = 14, c = "#0078d4") => s('<path d="M12 5v14M7 14l5 5 5-5"/>', sz, c),
            policy: (sz = 15, c = "#323130") => s('<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="M9 12l2 2 4-4"/>', sz, c),
            related: (sz = 15, c = "#0078d4") => s('<circle cx="10" cy="10" r="6"/><path d="M20 20l-4.5-4.5"/>', sz, c),
            file: (sz = 15, c = "#0078d4") => s('<path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><path d="M14 2v6h6"/>', sz, c),
            cloud: (sz = 15, c = "#0078d4") => s('<path d="M7 18a4 4 0 010-8 6 6 0 0111.5 1.5A3.5 3.5 0 0118 18z"/>', sz, c),
            doorOut: (sz = 22, c = "#a4262c") => s('<path d="M14 3H6a2 2 0 00-2 2v14a2 2 0 002 2h8"/><path d="M10 12h11M17 8l4 4-4 4"/>', sz, c),
            send: (sz = 20, c = "#323130") => s('<polygon points="2 3 22 12 2 21 6 12 2 3"/><path d="M6 12h16"/>', sz, c),
            share: (sz = 18, c = "#0078d4") => s('<circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><path d="M8.59 13.51l6.83 3.98M15.41 6.51l-6.82 3.98"/>', sz, c),
            poll: (sz = 20, c = "#ca5010") => s('<rect x="3" y="4" width="18" height="17" rx="1.5"/><path d="M3 9h18M7 14h6M7 17.5h10"/>', sz, c),
            bookings: (sz = 20, c = "#0078d4") => s('<rect x="4" y="5" width="16" height="15" rx="1.5"/><path d="M4 10h16M9 3v4M15 3v4M9 15l2 2 4-4"/>', sz, c),
            tasks: (sz = 18, c = "#0078d4") => s('<rect x="4" y="3" width="16" height="18" rx="1.5"/><path d="M8 9l2 2 4-4M8 15h8"/>', sz, c),
            zoom: (sz = 20, c = "#323130") => s('<circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4M11 8v6M8 11h6"/>', sz, c),
            exit: (sz = 15, c = "#323130") => s('<path d="M9 21H5a2 2 0 01-2-2V5a2 2 0 012-2h4"/><path d="M16 17l5-5-5-5M21 12H9"/>', sz, c)
        };
    },

    categoriesList: [
        { name: "Červená kategorie", color: "#d83b01", bg: "#f9d9d9", swatch: "#e85c5c" },
        { name: "Modrá kategorie", color: "#0078d4", bg: "#deecf9", swatch: "#3a96dd" },
        { name: "Nachová kategorie", color: "#8764b8", bg: "#efebf7", swatch: "#9b87da" },
        { name: "Oranžová kategorie", color: "#ca5010", bg: "#fdeadb", swatch: "#f77f3c" },
        { name: "Požadavek na spis", color: "#004578", bg: "#cfe4f5", swatch: "#2b658e" },
        { name: "Svátek", color: "#8764b8", bg: "#f4eefc", swatch: "#b89ee6" },
        { name: "Volno", color: "#038387", bg: "#e2f5f5", swatch: "#4ec2c6" },
        { name: "Zelená kategorie", color: "#107c10", bg: "#dff6dd", swatch: "#47b869" },
        { name: "Žlutá kategorie", color: "#eaa300", bg: "#fff4ce", swatch: "#fae34c" }
    ],

    init(container, mission, callbacks) {
        this.destroy();
        this.container = container;
        this.callbacks = callbacks;
        this.mission = mission;

        const openCalendarOnStart = ["m_outlook_8", "m_outlook_12", "m_outlook_13"].includes(mission?.id);

        this.state = {
            helpOpen: false,
            helpMissionId: null,
            helpShowHint: false,
            activeRail: openCalendarOnStart ? "calendar" : "mail",
            activeFolder: "Doručená pošta",
            favOpen: true,
            accOpen: true,
            collapsedGroups: [],
            expandedFolders: {
                "Doručená pošta": true,
                "Automatizace": false,
                "Reporting & BI": false,
                "Archiv projektů": false
            },
            mailFilter: "all", // 'all' | 'unread'
            advFilters: {
                unread: false,
                hasAttachments: false,
                categorized: false,
                flagged: false,
                important: false
            },
            sortBy: "date", // 'date' | 'sender' | 'subject'
            sortDir: "desc", // 'asc' | 'desc'
            selectedMailId: null,
            activeTab: "home",
            folderMails: {},
            zoomLevel: 100,
            translatedIds: {},

            // Kalendář
            calViewMode: "week", // 'day' | 'workweek' | 'week' | 'month'
            calWeekOffset: 0,
            calChecks: {
                primary: true,
                birthdays: false,
                team: false
            },
            bookingsOpen: false,
            shareCalOpen: false,
            shareCalEmail: "eva.vzorova@firma-priklad.cz",
            shareCalPerm: "Zobrazit všechny podrobnosti",

            // To Do / Copilot
            todoList: "Úkoly",
            todos: [
                { id: 1, title: "Zkontrolovat ticket INC-88412", done: false, list: "Důležité" },
                { id: 2, title: "Připravit podklady k reportu za září", done: false, list: "Můj den" },
                { id: 3, title: "Potvrdit termín nasazení na testovací prostředí", done: false, list: "Plánované" },
                { id: 4, title: "Dokončit školení práce s daty v Excelu", done: true, list: "Mám přiřazeno" },
                { id: 5, title: "Odpovědět na e-mail od Evy Vzorové", done: false, list: "E-mail s příznakem" }
            ],
            copilotMessages: [],

            // Backstage "Soubor"
            backstageOpen: false,
            backstageContext: "main", // 'main' | 'compose'

            // Modální okna
            optionsModalOpen: false,
            optionsTab: "general",
            signatureEditorOpen: false,
            signatureText: "Jana Testovací\nSenior analytik provozu\nODDĚLENÍ DIGITÁLNÍ TRANSFORMACE",
            emailTemplatesModalOpen: false,
            selectedEmailTemplate: "Moderní modrý",

            autoReplyModalOpen: false,
            autoReplyEnabled: false,
            autoReplyUseRange: false,
            autoReplyStartDate: "po 19.10.2026",
            autoReplyStartTime: "11:00",
            autoReplyEndDate: "út 20.10.2026",
            autoReplyEndTime: "11:00",
            autoReplyTab: "internal", // 'internal' | 'external'
            autoReplyText: "Dobrý den, ahoj,\n\nv tuto chvíli jsem mimo kancelář a budu k dispozici od 30.10.2026. Zaslanému e-mailu se budu věnovat co nejdříve po svém návratu.\nV případě urgentního požadavku jsem k dispozici na služebním čísle.\n\nDěkuji, s pozdravem\n\nJana Testovací\nSenior analytik provozu",
            autoReplyExternalText: "Dobrý den,\n\njsem mimo kancelář do 30.10.2026. V naléhavých případech prosím kontaktujte podpora@firma-priklad.cz.\n\nS pozdravem\nJana Testovací",

            // Compose / Nová zpráva
            attachments: [],
            searchTerm: "",
            composeWindowOpen: false,
            composeAppsOpen: false,
            composeTab: "message",
            myTemplatesOpen: false,
            composeTo: "",
            composeCc: "",
            composeSubject: "Šablona",
            composeBody: "",
            dictating: false,
            saveAsDialogOpen: false,
            saveAsFileName: "Šablona.msg",
            saveAsFileType: "msg",

            // Meeting / Schůzka
            meetingWindowOpen: false,
            meetingTab: "appointment",
            meetingTitle: "",
            meetingReq: "Eva Vzorová; Karel Příklad",
            meetingOpt: "",
            meetingTeamsEnabled: true,
            meetingBody: "Schůzka v Microsoft Teams\nPřipojit se: https://teams.example.com/meet/0000000000000?p=ukazka\nID schůzky: 339 724 107 071 576 5\nPřístupový kód: BE7Lv3Pw",
            roomsPanelOpen: true,
            roomFilterBuilding: "Seznam_mistnosti_Praha",
            roomFilterCap: "all",
            roomFilterFloor: "all",
            roomFilterFeat: "all",
            selectedRoom: "",
            selectedTimeSlot: null,
            autoPickMenuOpen: false,
            selectedCalendarEvent: null,

            // Task / Úkol z e-mailu
            taskWindowOpen: false,
            taskSubject: "",
            taskStatus: "Nezahájeno",
            taskPriority: "Střední",
            taskPct: "0%",
            taskReminderEnabled: false,
            taskReminderTime: "Nikdy",
            taskOwner: "Jana Testovací",
            taskBody: "",

            // Plovoucí dropdown (Ribbon, Filter, Attach, Sort, etc.)
            dropdown: null, // { type, x, y }

            // Kontextové menu pravého tlačítka myši
            ctxMenu: { open: false, x: 0, y: 0, mailId: null, subMenu: null },

            // Strom složek (šipka > POUZE u složek s reálnými podsložkami)
            folders: [
                { name: "Doručená pošta", count: 2, depth: 0, children: [] },
                { name: "!Monitoring", count: 0, depth: 1, children: [] },
                { name: "Automatizace", count: 2, depth: 1, children: ["Flow_fakturace", "Alert_SLA"] },
                { name: "Transformace CRM", count: 0, depth: 1, children: [] },
                { name: "WebDev", count: 0, depth: 1, children: [] },
                { name: "PyAnalytics", count: 0, depth: 1, children: [] },
                { name: "! Kampaně", count: 0, depth: 1, children: [] },
                { name: "Datový sklad", count: 0, depth: 1, children: [] },
                { name: "Bezpečnost", count: 0, depth: 1, children: [] },
                { name: "Reporting & BI", count: 0, depth: 1, children: ["Mesicni_reporty", "KPI_prehled"] },
                { name: "Archiv projektů", count: 0, depth: 1, children: ["2025_uzavreno"] },
                { name: "Fakturace_2026", count: 0, depth: 1, children: [] },
                { name: "Archiv", count: 0, depth: 0, children: [] },
                { name: "Odstraněná pošta", count: 0, depth: 0, children: [] }
            ],

            // Anonymizované firemní e-maily
            mails: [
                {
                    id: 201,
                    group: "Dnes",
                    sender: "Karel Příklad (ServiceDesk)",
                    initials: "KP",
                    avatarColor: "#607d8b",
                    email: "servicedesk@firma-priklad.cz",
                    subject: "Ticket (INC-88412) Chyba synchronizace modulu plateb - vrácen kód 'NotFound'",
                    time: "11:46",
                    dateOrder: 202610191146,
                    unread: false,
                    important: true,
                    hasAttachments: true,
                    category: null,
                    flag: null,
                    body: `<p><strong>Karel Příklad</strong> aktualizoval(a) požadavek v systému ServiceDesk:</p>
                           <p style="margin:10px 0;"><a href="#" style="color:#0078d4;">INC-88412: Chyba synchronizace modulu plateb - vrácen kód 'NotFound'</a></p>
                           <p><strong>Změnil:</strong> Karel Příklad<br><strong>Cílová verze opravy:</strong> 2026.4.0<br><strong>Příloha:</strong> log_synchronizace.txt</p>`
                },
                {
                    id: 202,
                    group: "Dnes",
                    sender: "Eva Vzorová",
                    initials: "EV",
                    avatarColor: "#0078d4",
                    email: "eva.vzorova@firma-priklad.cz",
                    subject: "BI Sklad - zpoždění ranního přenosu prodejních dat a faktura za Q3",
                    time: "08:24",
                    dateOrder: 202610190824,
                    unread: true,
                    important: true,
                    hasAttachments: true,
                    category: null,
                    flag: null,
                    body: `<p>Dobrý den,</p><p style="margin-top:8px;">dnešní ranní nahrávání dat do centrálního úložiště má zpoždění přibližně 40 minut z důvodu noční optimalizace databáze. Zároveň přikládám přehled – faktura za Q3 je ke kontrole.</p>`
                },
                {
                    id: 203,
                    group: "Dnes",
                    sender: "notifikace@firma-priklad.cz",
                    initials: "NC",
                    avatarColor: "#038387",
                    email: "notifikace@firma-priklad.cz",
                    subject: "Přehled změn komponent v ePortálu",
                    time: "6:06",
                    dateOrder: 202610190606,
                    unread: false,
                    important: false,
                    hasAttachments: false,
                    category: null,
                    flag: null,
                    body: `<p>Automatický denní souhrn nasazených změn na testovacím prostředí ePortálu.</p>`
                },
                {
                    id: 204,
                    group: "Včera",
                    sender: "Tomáš Modelový",
                    initials: "TM",
                    avatarColor: "#498205",
                    email: "tomas.modelovy@firma-priklad.cz",
                    subject: "REL-4120 – Klientská zóna – úprava formulářů a šablon...",
                    time: "ne 23:05",
                    dateOrder: 202610182305,
                    unread: false,
                    important: false,
                    hasAttachments: true,
                    category: null,
                    flag: "done",
                    body: `<p>Ahoj, přikládám finální specifikaci pro nasazení balíčku REL-4120 do produkce.</p>`
                },
                {
                    id: 205,
                    group: "Minulý týden",
                    sender: "Radka Ukázková (Jira)",
                    initials: "RU",
                    avatarColor: "#e3008c",
                    email: "jira@firma-priklad.cz",
                    subject: "Jira Radka Ukázková vás zmínil(a) u úkolu US-90412...",
                    time: "čt 15.10",
                    dateOrder: 202610151420,
                    unread: false,
                    important: false,
                    hasAttachments: false,
                    category: { name: "Červená kategorie", color: "#d83b01", bg: "#f9d9d9" },
                    flag: null,
                    body: `<p><strong>Radka Ukázková</strong> <strong>vás zmínil(a) u úkolu</strong> <a href="#" style="color:#0078d4;">US-90412</a></p>
                           <div style="border-left:3px solid #d2d0ce; padding-left:12px; margin-top:10px;">
                               <p style="font-size:14px; color:#0078d4;">Kontrola výpočtu marže v novém ceníku</p>
                               <p style="margin-top:6px;">Prosím o prověření výpočtu na straně frontendu i backendu. Díky!</p>
                               <p style="margin-top:6px;">FYI <a href="#" style="color:#0078d4;">Jana Testovací</a></p>
                           </div>`
                },
                {
                    id: 206,
                    group: "Minulý týden",
                    sender: "Michal Pokusný",
                    initials: "MP",
                    avatarColor: "#8764b8",
                    email: "michal.pokusny@firma-priklad.cz",
                    subject: "Michal Pokusný vám nasdílel(a) soubor Strategicky_plan_2026...",
                    time: "út 13.10",
                    dateOrder: 202610131110,
                    unread: true,
                    important: false,
                    hasAttachments: false,
                    category: null,
                    flag: null,
                    body: `<p>Kolega <strong>Michal Pokusný</strong> s vámi sdílel dokument v úložišti OneDrive.</p>`
                },
                {
                    id: 207,
                    group: "Před dvěma týdny",
                    sender: "Pavla Ilustrační",
                    initials: "PI",
                    avatarColor: "#ca5010",
                    email: "pavla.ilustracni@example.com",
                    subject: "Potvrzení - aktivace vzdělávací licence AkademiaPlus",
                    time: "07.10.2026",
                    dateOrder: 202610071000,
                    unread: false,
                    important: false,
                    hasAttachments: false,
                    category: null,
                    flag: null,
                    body: `<p>Dobrý den, vaše firemní vzdělávací licence byla úspěšně prodloužena na další období.</p>`
                },
                {
                    id: 208,
                    group: "Před třemi týdny",
                    sender: "Lenka Zkušební (ext) (Jira)",
                    initials: "LZ",
                    avatarColor: "#004578",
                    email: "jira@example.com",
                    subject: "Jira (TASK-30511) Modul Smlouvy 2.0 - po přidání přílohy...",
                    time: "02.10.2026",
                    dateOrder: 202610020900,
                    unread: false,
                    important: false,
                    hasAttachments: true,
                    category: null,
                    flag: null,
                    body: `<p>Automatická notifikace o změně stavu testovacího scénáře TASK-30511.</p>`
                }
            ]
        };

        if (mission?.id === "m_forms_0") {
            this.state.mails.unshift({
                id: 209,
                group: "Dnes",
                sender: "Karel Příklad",
                initials: "KP",
                avatarColor: "#0078d4",
                email: "karel.priklad@firma-priklad.cz",
                subject: "Pozvánka k vyplnění znalostního kvízu v Microsoft Forms",
                time: "09:15",
                dateOrder: 202610190915,
                unread: true,
                important: true,
                hasAttachments: false,
                category: null,
                flag: null,
                body: `<p>Dobrý den,</p>
                       <p style="margin:10px 0;">zvu tě k vyplnění krátkého znalostního kvízu. Otevři prosím formulář Microsoft Forms pomocí následujícího odkazu:</p>
                       <p style="margin:14px 0;"><a href="#" data-ol-forms-quiz-link style="color:#0078d4; text-decoration:underline; font-weight:600;">Otevřít kvíz v Microsoft Forms</a></p>
                       <p>Děkuji!</p>
                       <p style="margin-top:14px;">Karel</p>`
            });
        }

        this.state.folderMails = this.buildFolderMails();

        // Globální handlery (čistě odregistrované v destroy())
        this._docClickHandler = (e) => {
            if (!this.state) return;
            const inCtx = e.target.closest(".ol-ctx-popup");
            const inDd = e.target.closest(".ol-dropdown");
            const isTrigger = e.target.closest("[data-ol-dd-trigger]");
            const isAutoPick = e.target.closest("#ol-btn-autopick");
            let changed = false;
            if (this.state.ctxMenu.open && !inCtx) {
                this.state.ctxMenu.open = false;
                this.state.ctxMenu.subMenu = null;
                changed = true;
            }
            if (this.state.dropdown && !inDd && !isTrigger) {
                this.state.dropdown = null;
                changed = true;
            }
            if (this.state.autoPickMenuOpen && !isAutoPick && !inCtx) {
                this.state.autoPickMenuOpen = false;
                changed = true;
            }
            if (changed) this.render();
        };

        this._docKeyHandler = (e) => {
            if (!this.state || e.key !== "Escape") return;
            const s = this.state;
            if (s.ctxMenu.open) { s.ctxMenu.open = false; s.ctxMenu.subMenu = null; this.render(); return; }
            if (s.dropdown) { s.dropdown = null; this.render(); return; }
            if (s.autoPickMenuOpen) { s.autoPickMenuOpen = false; this.render(); return; }
            if (s.saveAsDialogOpen) { s.saveAsDialogOpen = false; this.render(); return; }
            if (s.backstageOpen) { s.backstageOpen = false; this.render(); return; }
            if (s.emailTemplatesModalOpen) { s.emailTemplatesModalOpen = false; this.render(); return; }
            if (s.bookingsOpen) { s.bookingsOpen = false; this.render(); return; }
            if (s.shareCalOpen) { s.shareCalOpen = false; this.render(); return; }
        };

        document.addEventListener("click", this._docClickHandler);
        document.addEventListener("keydown", this._docKeyHandler);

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
    },

    // Helper pro misi 1 / 5: při kategorizaci emitovat správnou akci
    emitCategoryAction() {
        const target = this.mission?.targetCondition?.action;
        if (target === "outlook_categorize") {
            this.callbacks?.onAction?.({ action: "outlook_categorize", completed: true });
        } else {
            this.callbacks?.onAction?.({ action: "outlook_context_workflow", completed: true });
        }
    },

    emit(action, extra = {}) {
        this.callbacks?.onAction?.({ action, completed: true, ...extra });
    },

    info(msg) {
        this.callbacks?.onInfo?.(msg);
    },

    mistake(msg) {
        this.callbacks?.onMistake?.(msg);
    },

    // Pomocné vygenerování realistických zpráv do podsložek
    buildFolderMails() {
        const templates = [
            { sender: "Jan Ukázkový", subject: "Podklady k reportu za září", body: "<p>Dobrý den, v příloze posílám podklady k měsíčnímu reportu.</p>", hasAttachments: true },
            { sender: "Marta Testová", subject: "Zápis z porady oddělení", body: "<p>Ahoj, v příloze je zápis z dnešní porady včetně úkolů.</p>", hasAttachments: false },
            { sender: "Systém SharePoint", subject: "Dokument byl upraven", body: "<p>Dokument byl upraven uživatelem Petr Ukázka. Změny si zobrazte v knihovně.</p>", hasAttachments: false },
            { sender: "Ondřej Příklad", subject: "Re: Termín nasazení", body: "<p>Termín nasazení posouvám na úterý. Dej vědět, jestli to vyhovuje.</p>", hasAttachments: false },
            { sender: "Lucie Ilustrační", subject: "Pozvánka na školení Excel", body: "<p>Zveme vás na interní školení práce s daty v Excelu.</p>", hasAttachments: true },
            { sender: "Notifikace Jira", subject: "Změna stavu u úkolu TASK-30612", body: "<p>Úkol TASK-30612 přešel do stavu Ke kontrole.</p>", hasAttachments: false }
        ];
        const groups = ["Dnes", "Včera", "Minulý týden", "Před dvěma týdny", "Před třemi týdny"];
        const palette = ["#607d8b", "#0078d4", "#038387", "#498205", "#8764b8", "#ca5010"];
        const allNames = new Set(["Odeslaná pošta", "Archiv", "Odstraněná pošta"]);
        this.state.folders.forEach(f => {
            allNames.add(f.name);
            (f.children || []).forEach(c => allNames.add(c));
        });
        let seed = 1;
        const rnd = () => {
            seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
            return seed / 4294967296;
        };
        const result = {};
        Array.from(allNames).forEach((name, folderIdx) => {
            if (name === "Doručená pošta") return;
            if (name === "Archiv" || name === "Odstraněná pošta") {
                result[name] = [];
                return;
            }
            seed = [...name].reduce((a, ch) => (Math.imul(a, 31) + ch.charCodeAt(0)) >>> 0, 7);
            const count = 2 + Math.floor(rnd() * 4);
            result[name] = Array.from({ length: count }, (_, i) => {
                const t = templates[Math.floor(rnd() * templates.length)];
                const hh = String(8 + Math.floor(rnd() * 10)).padStart(2, "0");
                const mm = String(Math.floor(rnd() * 60)).padStart(2, "0");
                const slug = t.sender.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, ".");
                return {
                    id: 1001 + folderIdx * 100 + i,
                    group: groups[Math.floor(rnd() * groups.length)],
                    sender: t.sender,
                    initials: t.sender.split(" ").map(w => w[0]).join("").slice(0, 2).toUpperCase(),
                    avatarColor: palette[Math.floor(rnd() * palette.length)],
                    email: `${slug}@firma-priklad.cz`,
                    subject: t.subject,
                    time: `${hh}:${mm}`,
                    dateOrder: 202610100000 + folderIdx * 100 + i,
                    unread: rnd() < 0.25,
                    important: false,
                    hasAttachments: t.hasAttachments,
                    category: null,
                    flag: null,
                    body: t.body
                };
            });
        });
        return result;
    },

    findMail(id) {
        if (id == null) return null;
        const s = this.state;
        return s.mails.find(m => m.id === id) || Object.values(s.folderMails).flat().find(m => m.id === id) || null;
    },

    findMailLocation(id) {
        const s = this.state;
        const idx = s.mails.findIndex(m => m.id === id);
        if (idx >= 0) return { list: s.mails, index: idx, folder: "Doručená pošta" };
        for (const [folder, list] of Object.entries(s.folderMails)) {
            const i = list.findIndex(m => m.id === id);
            if (i >= 0) return { list, index: i, folder };
        }
        return null;
    },

    moveMailToFolder(id, targetFolder) {
        const loc = this.findMailLocation(id);
        if (!loc) return null;
        if (loc.folder === targetFolder) return loc.list[loc.index];
        const [mail] = loc.list.splice(loc.index, 1);
        const s = this.state;
        if (targetFolder === "Doručená pošta") {
            s.mails.unshift(mail);
        } else {
            if (!s.folderMails[targetFolder]) s.folderMails[targetFolder] = [];
            s.folderMails[targetFolder].unshift(mail);
        }
        if (s.selectedMailId === id) s.selectedMailId = null;
        this.updateFolderUnreadCounts();
        return mail;
    },

    updateFolderUnreadCounts() {
        const s = this.state;
        s.folders.forEach(f => {
            const list = f.name === "Doručená pošta" ? s.mails : (s.folderMails[f.name] || []);
            f.count = list.filter(m => m.unread).length;
        });
    },

    currentMails() {
        const s = this.state;
        if (s.activeFolder === "Doručená pošta") return s.mails;
        return s.folderMails[s.activeFolder] || [];
    },

    getFilteredMails() {
        const s = this.state;
        const term = s.searchTerm.trim().toLowerCase();
        const af = s.advFilters;
        let list = this.currentMails().filter(m => {
            if (s.mailFilter === "unread" && !m.unread) return false;
            if (af.unread && !m.unread) return false;
            if (af.hasAttachments && !m.hasAttachments) return false;
            if (af.categorized && !m.category) return false;
            if (af.flagged && m.flag !== "followup") return false;
            if (af.important && !m.important) return false;
            if (term) {
                const hay = `${m.sender} ${m.subject} ${m.email} ${m.body}`.toLowerCase();
                if (!hay.includes(term)) return false;
            }
            return true;
        });

        const dir = s.sortDir === "asc" ? 1 : -1;
        list = [...list].sort((a, b) => {
            if (s.sortBy === "sender") return a.sender.localeCompare(b.sender, "cs") * dir;
            if (s.sortBy === "subject") return a.subject.localeCompare(b.subject, "cs") * dir;
            return ((a.dateOrder || 0) - (b.dateOrder || 0)) * dir;
        });
        return list;
    },

    hasActiveAdvFilter() {
        const af = this.state.advFilters;
        return af.unread || af.hasAttachments || af.categorized || af.flagged || af.important;
    },

    openDropdown(type, anchorEl) {
        const s = this.state;
        if (s.dropdown && s.dropdown.type === type) {
            s.dropdown = null;
            this.render();
            return;
        }
        const rect = anchorEl.getBoundingClientRect();
        const x = Math.max(8, Math.min(rect.left, window.innerWidth - 260));
        const y = Math.max(8, Math.min(rect.bottom + 2, window.innerHeight - 320));
        s.ctxMenu.open = false;
        s.dropdown = { type, x, y };
        this.render();
    },

    // Obsah záložek pásu karet (Posílání a příjem, Složka, Zobrazení, Nápověda)
    getRibbonTabs() {
        const ic = this.icon;
        return {
            send: [
                { title: "Poslat a přijmout", buttons: [{ label: "Poslat a přijmout<br>ve všech složkách", ico: ic.sync(22, "#0078d4") }, { label: "Aktualizovat<br>složku", ico: ic.folder(22, "#0078d4") }, { label: "Poslat všechno", ico: ic.send(22, "#0078d4") }, { label: "Skupiny pro odeslání<br>a přijímání ▾", ico: ic.users(22, "#323130") }] },
                { title: "Stáhnout", buttons: [{ label: "Zobrazit<br>průběh", ico: ic.clock(22, "#0078d4") }, { label: "Zrušit vše", ico: ic.ignore(22, "#a4262c") }] },
                { title: "Server", buttons: [{ label: "Stáhnout<br>záhlaví", ico: ic.mail(22, "#323130") }, { label: "Označit ke stažení ▾", ico: ic.tag(22, "#0078d4") }, { label: "Zpracovat<br>záhlaví ▾", ico: ic.rules(22, "#323130") }] },
                { title: "Předvolby", buttons: [{ label: "Předvolby<br>stahování ▾", ico: ic.settings(22, "#323130") }, { label: "Pracovat<br>offline", ico: ic.cloud(22, "#605e5c") }] }
            ],
            folder: [
                { title: "Nová", buttons: [{ label: "Nová<br>složka", ico: ic.folder(22, "#107c10") }, { label: "Nová složka<br>hledání", ico: ic.search(22, "#0078d4") }] },
                { title: "Akce", buttons: [{ label: "Přejmenovat<br>složku", ico: ic.editor(22, "#323130") }, { label: "Přesunout<br>složku", ico: ic.folderMove(22, "#0078d4") }, { label: "Odstranit<br>složku", ico: ic.trash(22, "#a4262c") }] },
                { title: "Vyčistit", buttons: [{ label: "Označit vše<br>jako přečtené", ico: ic.check(22, "#107c10"), id: "ol-folder-markread" }, { label: "Spustit<br>pravidla", ico: ic.rules(22, "#0078d4") }, { label: "Vyčistit<br>složku ▾", ico: ic.broom(22, "#323130") }, { label: "Obnovit odstraněnou<br>poštu", ico: ic.undo(22, "#323130") }] },
                { title: "Vlastnosti", buttons: [{ label: "Zásady", ico: ic.policy(22, "#323130") }, { label: "Automatická<br>archivace", ico: ic.archive(22, "#107c10") }, { label: "Oprávnění<br>složky", ico: ic.lock(22, "#323130") }, { label: "Vlastnosti<br>složky", ico: ic.info(22, "#0078d4") }] }
            ],
            view: [
                { title: "Aktuální zobrazení", buttons: [{ label: "Změnit<br>zobrazení ▾", ico: ic.sync(22, "#0078d4") }, { label: "Nastavení<br>zobrazení", ico: ic.settings(22, "#323130") }, { label: "Obnovit<br>zobrazení", ico: ic.undo(22, "#323130") }] },
                { title: "Zprávy", buttons: [{ label: "Zobrazit jako<br>konverzace", ico: ic.mail(22, "#0078d4") }, { label: "Nastavení<br>konverzace ▾", ico: ic.settings(22, "#323130") }] },
                { title: "Uspořádání", buttons: [{ label: "Datum", ico: ic.calendar(22, "#0078d4") }, { label: "Od", ico: ic.users(22, "#323130") }, { label: "Kategorie", ico: ic.catGrid(20) }, { label: "Obrátit pořadí<br>řazení", ico: ic.repeat(20, "#323130"), id: "ol-view-reverse" }] },
                { title: "Rozložení", buttons: [{ label: "Podokno<br>složek ▾", ico: ic.folder(22, "#323130") }, { label: "Podokno<br>čtení ▾", ico: ic.reader(22, "#323130") }, { label: "Panel<br>úkolů ▾", ico: ic.tasks(22, "#0078d4") }] },
                { title: "Asistivní čtečka", buttons: [{ label: "Asistivní<br>čtečka", ico: ic.reader(22, "#0078d4") }] }
            ],
            help: [
                { title: "Pomoc", buttons: [{ label: "Nápověda", ico: ic.help(22, "#0078d4"), id: "ol-help-open" }, { label: "Co chcete<br>udělat?", ico: ic.bulb(22, "#eaa300") }] },
                { title: "Zpětná vazba", buttons: [{ label: "Odeslat<br>zpětnou vazbu", ico: ic.mail(22, "#323130") }] },
                { title: "Informace", buttons: [{ label: "Možnosti", ico: ic.settings(22, "#323130"), id: "ol-help-options" }] }
            ]
        };
    },

    // Strom složek (bez inline e-mailů uvnitř složek!)
    renderFolderRow(f) {
        const s = this.state;
        const hasChildren = Array.isArray(f.children) && f.children.length > 0;
        const expanded = !!s.expandedFolders[f.name];
        const escName = this.escapeHtml(f.name);
        return `
            <div class="ol-fitem ${f.depth === 1 ? "sub" : ""} ${s.activeFolder === f.name ? "active" : ""}" data-ol-folder="${escName}">
                <span class="ol-fname">
                    ${hasChildren
                        ? `<span class="ol-fchev" data-ol-fexp="${escName}">${expanded ? "∨" : "›"}</span>`
                        : `<span class="ol-fchev-spacer"></span>`}
                    <span style="overflow:hidden; text-overflow:ellipsis;">${escName}</span>
                </span>
                ${f.count ? `<span class="ol-fcount">${f.count}</span>` : ""}
            </div>
            ${hasChildren && expanded ? f.children.map(child => {
                const cList = s.folderMails[child] || [];
                const cUnread = cList.filter(m => m.unread).length;
                const escChild = this.escapeHtml(child);
                return `
                    <div class="ol-fitem child ${s.activeFolder === child ? "active" : ""}" data-ol-folder="${escChild}">
                        <span class="ol-fname">
                            <span class="ol-fchev-spacer"></span>
                            <span style="overflow:hidden; text-overflow:ellipsis;">${escChild}</span>
                        </span>
                        ${cUnread ? `<span class="ol-fcount">${cUnread}</span>` : ""}
                    </div>
                `;
            }).join("") : ""}
        `;
    },

    renderRibbon() {
        const s = this.state;
        if (s.activeRail !== "mail" && s.activeRail !== "calendar") return "";
        if (s.activeTab === "home") {
            return s.activeRail === "mail" ? this.renderMailRibbon() : this.renderCalendarRibbon();
        }
        const groups = this.getRibbonTabs()[s.activeTab] || [];
        return `
            <div class="ol-ribbon">
                ${groups.map(g => `
                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            ${g.buttons.map(b => `
                                <button class="ol-rbtn-lg" ${b.id ? `id="${b.id}"` : ""}>
                                    <span class="ol-rbtn-ico">${b.ico}</span>
                                    <span>${b.label}</span>
                                </button>
                            `).join("")}
                        </div>
                        <div class="ol-rgroup-title">${g.title}</div>
                    </div>
                `).join("")}
            </div>
        `;
    },

    renderWorkspaceView() {
        switch (this.state.activeRail) {
            case "calendar": return this.renderCalendarView();
            case "todo": return this.renderTodoView();
            case "copilot": return this.renderCopilotView();
            case "onedrive": return this.renderOneDriveView();
            case "people": return this.renderPeopleView();
            case "apps": return this.renderAppsView();
            default: return this.renderMailView();
        }
    },

    getCourseMissions() {
        const data = typeof GAME_DATA !== "undefined" ? GAME_DATA : null;
        const all = (data && data.missions) || [];
        return all.filter(m => m.appModule === "outlook");
    },

    isSolved(missionId) {
        return typeof this.callbacks?.isMissionSolved === "function" && this.callbacks.isMissionSolved(missionId);
    },

    renderHelpPanel() {
        const s = this.state;
        const course = this.getCourseMissions();
        const mission = course.find(m => m.id === s.helpMissionId) || this.mission;
        if (!mission) return "";
        return `
            <aside class="ol-help-panel">
                <div class="ol-help-header">
                    <span>Nápověda</span>
                    <button class="ol-help-close" id="ol-help-close" title="Zavřít">✕</button>
                </div>
                <div class="ol-help-body">
                    <div class="ol-help-label">Úkol</div>
                    <div class="ol-help-topic">${this.escapeHtml(mission.topic)}</div>
                    <div class="ol-help-label">Zadání</div>
                    <div class="ol-help-text">${this.escapeHtml(mission.taskDescription)}</div>
                    ${s.helpShowHint
                        ? `<div class="ol-help-label">Nápověda</div><div class="ol-help-text ol-help-hint">${this.escapeHtml(mission.hint)}</div>`
                        : `<button class="ol-help-hint-btn" id="ol-help-hint-toggle">Zobrazit nápovědu</button>`}
                    ${course.length > 1 ? `
                        <div class="ol-help-label" style="margin-top:14px;">Další úkoly kurzu</div>
                        ${course.filter(m => m.id !== mission.id).map(m => `
                            <div class="ol-help-link" data-ol-help-mission="${m.id}">${this.isSolved(m.id) ? "✓ " : ""}${this.escapeHtml(m.topic)}</div>
                        `).join("")}
                    ` : ""}
                </div>
            </aside>
        `;
    },

    renderTodoView() {
        const s = this.state;
        const lists = ["Můj den", "Důležité", "Plánované", "Mám přiřazeno", "E-mail s příznakem", "Úkoly", "Úkoly kurzu"];
        if (s.todoList === "Úkoly kurzu") {
            const missions = this.getCourseMissions();
            const solved = missions.filter(m => this.isSolved(m.id)).length;
            return `
                <section class="ol-app-view">
                    <aside class="ol-app-side">
                        <div class="ol-app-side-title">Úkoly</div>
                        ${lists.map(l => `<div class="ol-app-side-item ${s.todoList === l ? "active" : ""}" data-ol-todolist="${l}">${l}</div>`).join("")}
                    </aside>
                    <div class="ol-app-main">
                        <div class="ol-app-title">Úkoly kurzu (${solved}/${missions.length} splněno)</div>
                        <div style="font-size:12px; color:#605e5c; margin-bottom:10px;">Kliknutím na úkol zobrazíte jeho zadání a nápovědu. Splnění se eviduje jen během této relace.</div>
                        ${missions.map(m => `
                            <div class="ol-todo-item ${this.isSolved(m.id) ? "done" : ""}" data-ol-course-task="${m.id}">
                                <span class="ol-todo-check">${this.isSolved(m.id) ? "✓" : ""}</span>
                                <span>${this.escapeHtml(m.topic)}</span>
                            </div>
                        `).join("")}
                    </div>
                </section>
            `;
        }
        const tasks = s.todos.filter(t => s.todoList === "Úkoly" || t.list === s.todoList);
        return `
            <section class="ol-app-view">
                <aside class="ol-app-side">
                    <div class="ol-app-side-title">Úkoly</div>
                    ${lists.map(l => `<div class="ol-app-side-item ${s.todoList === l ? "active" : ""}" data-ol-todolist="${l}">${l}</div>`).join("")}
                </aside>
                <div class="ol-app-main">
                    <div class="ol-app-title">${s.todoList}</div>
                    <div class="ol-todo-add">
                        <input type="text" id="ol-todo-input" placeholder="Přidat úkol">
                        <button id="ol-todo-add-btn">Přidat</button>
                    </div>
                    ${tasks.map(t => `
                        <div class="ol-todo-item ${t.done ? "done" : ""}" data-ol-todo="${t.id}">
                            <span class="ol-todo-check">${t.done ? "✓" : ""}</span>
                            <span>${this.escapeHtml(t.title)}</span>
                        </div>
                    `).join("")}
                </div>
            </section>
        `;
    },

    renderCopilotView() {
        const s = this.state;
        return `
            <section class="ol-app-view">
                <aside class="ol-app-side">
                    <div class="ol-app-side-item" id="ol-cop-new">+ Nová konverzace</div>
                    <div class="ol-app-side-title">Dnes</div>
                    <div class="ol-app-side-item active">Plán práce na týden</div>
                    <div class="ol-app-side-item">Shrnutí e-mailů</div>
                    <div class="ol-app-side-title">Agenti</div>
                    <div class="ol-app-side-item">Agent Excel</div>
                </aside>
                <div class="ol-app-main ol-cop-main">
                    ${s.copilotMessages.length === 0 ? `
                        <div class="ol-cop-hello">
                            <div>${this.icon.copilot(44)}</div>
                            <h2>Jak vám mohu pomoci?</h2>
                        </div>
                    ` : ""}
                    <div class="ol-cop-chat">
                        ${s.copilotMessages.map(m => `<div class="ol-cop-msg ${m.role}">${this.escapeHtml(m.text)}</div>`).join("")}
                    </div>
                    <div class="ol-cop-input">
                        <input type="text" id="ol-cop-input" placeholder="Zeptejte se na cokoliv">
                        <button id="ol-cop-send">➤</button>
                    </div>
                </div>
            </section>
        `;
    },

    renderOneDriveView() {
        const ic = this.icon;
        const files = [
            [ic.folder(16, "#ca5010"), "Dokumenty projektu", "—", "Před 2 dny"],
            [ic.folder(16, "#0078d4"), "Sdílené s vámi", "—", "Včera"],
            [ic.file(16, "#107c10"), "Strategicky_plan_2026.xlsx", "2,4 MB", "út 13.10"],
            [ic.file(16, "#0078d4"), "Zápis z porady.docx", "128 kB", "čt 15.10"],
            [ic.file(16, "#d83b01"), "Prezentace_Q4.pptx", "5,1 MB", "07.10.2026"],
            [ic.file(16, "#a4262c"), "Návod_Outlook.pdf", "890 kB", "02.10.2026"]
        ];
        return `
            <section class="ol-app-view">
                <aside class="ol-app-side">
                    <div class="ol-app-side-title">OneDrive</div>
                    <div class="ol-app-side-item active">Moje soubory</div>
                    <div class="ol-app-side-item">Sdíleno se mnou</div>
                    <div class="ol-app-side-item">Nedávné</div>
                    <div class="ol-app-side-item">Koš</div>
                </aside>
                <div class="ol-app-main">
                    <div class="ol-app-title">Moje soubory</div>
                    <table class="ol-app-table">
                        <thead><tr><th>Název</th><th>Velikost</th><th>Změněno</th></tr></thead>
                        <tbody>
                            ${files.map(f => `<tr><td><span style="display:inline-flex;align-items:center;gap:8px;">${f[0]} ${f[1]}</span></td><td>${f[2]}</td><td>${f[3]}</td></tr>`).join("")}
                        </tbody>
                    </table>
                </div>
            </section>
        `;
    },

    renderPeopleView() {
        const people = [
            ["Eva Vzorová", "eva.vzorova@firma-priklad.cz", "BI analytik"],
            ["Michal Pokusný", "michal.pokusny@firma-priklad.cz", "Projektový manažer"],
            ["Karel Příklad", "servicedesk@firma-priklad.cz", "ServiceDesk"],
            ["Radka Ukázková", "jira@firma-priklad.cz", "Vývojářka"],
            ["Tomáš Modelový", "tomas.modelovy@firma-priklad.cz", "Business analytik"]
        ];
        return `
            <section class="ol-app-view">
                <aside class="ol-app-side">
                    <div class="ol-app-side-title">Lidé</div>
                    <div class="ol-app-side-item active">Kontakty</div>
                    <div class="ol-app-side-item">Oblíbené</div>
                </aside>
                <div class="ol-app-main">
                    <div class="ol-app-title">Kontakty</div>
                    <table class="ol-app-table">
                        <thead><tr><th>Jméno</th><th>E-mail</th><th>Funkce</th></tr></thead>
                        <tbody>
                            ${people.map(p => `<tr><td>${p[0]}</td><td>${p[1]}</td><td>${p[2]}</td></tr>`).join("")}
                        </tbody>
                    </table>
                </div>
            </section>
        `;
    },

    renderAppsView() {
        const ic = this.icon;
        const apps = [
            { rail: "mail", icon: ic.mail(28, "#0078d4"), name: "Pošta" },
            { rail: "calendar", icon: ic.calendar(28, "#0078d4"), name: "Kalendář" },
            { rail: "people", icon: ic.users(28, "#0078d4"), name: "Lidé" },
            { rail: "todo", icon: ic.tasks(28, "#0078d4"), name: "Úkoly" },
            { rail: "copilot", icon: ic.copilot(30), name: "Copilot" },
            { rail: "onedrive", icon: ic.cloud(28, "#0078d4"), name: "OneDrive" }
        ];
        return `
            <section class="ol-app-view">
                <div class="ol-app-main">
                    <div class="ol-app-title">Aplikace</div>
                    <div class="ol-tile-grid">
                        ${apps.map(a => `
                            <div class="ol-tile" data-ol-rail="${a.rail}">
                                <div>${a.icon}</div>
                                <div>${a.name}</div>
                            </div>
                        `).join("")}
                    </div>
                </div>
            </section>
        `;
    },

    // Hlavní vykreslení aplikace
    render() {
        const s = this.state;
        const ic = this.icon;
        this.updateFolderUnreadCounts();
        const curMails = this.currentMails();
        const totalItems = curMails.length;
        const totalUnread = curMails.filter(m => m.unread).length;

        this.container.innerHTML = `
            <div class="ol-app" id="ol-root">
                <!-- 1. HORNÍ MODRÁ LIŠTA OKNA -->
                <header class="ol-titlebar">
                    <div class="ol-titlebar-left">
                        <button class="ol-qaccess-icon" id="ol-qat-sync" title="Odeslat a přijmout vše">${ic.sync(14, "#fff")}</button>
                        <button class="ol-qaccess-icon" title="Zpět">${ic.undo(14, "#fff")}</button>
                        <button class="ol-qaccess-icon" title="Přizpůsobit panel nástrojů Rychlý přístup" style="font-size:10px;">▾</button>
                    </div>
                    <div class="ol-search-box">
                        ${ic.search(14, "#005a9e")}
                        <input type="text" id="ol-search-input" placeholder="Hledat" value="${this.escapeHtml(s.searchTerm)}">
                        ${s.searchTerm ? `<button class="ol-search-clear" id="ol-search-clear" title="Vymazat hledání">✕</button>` : ""}
                    </div>
                    <div class="ol-titlebar-right">
                        <div class="ol-avatar-top" id="ol-top-avatar" title="Jana Testovací (jana.testovaci@firma-priklad.cz)">JT</div>
                        <button class="ol-qaccess-icon" title="Oznámení">${ic.bell(14, "#fff")}</button>
                        <div class="ol-win-controls">
                            <button class="ol-win-btn" title="Minimalizovat">─</button>
                            <button class="ol-win-btn" title="Maximalizovat">☐</button>
                            <button class="ol-win-btn close" title="Zavřít">✕</button>
                        </div>
                    </div>
                </header>

                <!-- 2. HORNÍ MENU KARTY -->
                <nav class="ol-menubar">
                    <div class="ol-menubar-left">
                        <div class="ol-menu-item file-btn" id="ol-btn-file-main">Soubor</div>
                        <div class="ol-menu-item ${s.activeTab === "home" ? "active" : ""}" data-ol-tab="home">Domů</div>
                        <div class="ol-menu-item ${s.activeTab === "send" ? "active" : ""}" data-ol-tab="send">Posílání a příjem</div>
                        <div class="ol-menu-item ${s.activeTab === "folder" ? "active" : ""}" data-ol-tab="folder">Složka</div>
                        <div class="ol-menu-item ${s.activeTab === "view" ? "active" : ""}" data-ol-tab="view">Zobrazení</div>
                        <div class="ol-menu-item ${s.activeTab === "help" ? "active" : ""}" data-ol-tab="help">Nápověda</div>
                    </div>
                    <div class="ol-menubar-right">
                        <span>Vyzkoušejte nový Outlook <span class="ol-toggle-switch" title="Klasický Outlook"></span></span>
                        <span class="ol-copilot-pill" id="ol-top-copilot">${ic.copilot(14)} Copilot ▾</span>
                    </div>
                </nav>

                <!-- 3. PÁS KARET -->
                ${this.renderRibbon()}

                <!-- 4. HLAVNÍ PRACOVNÍ PLOCHA -->
                <div class="ol-workspace">
                    <aside class="ol-appbar">
                        <div class="ol-appbar-btn ${s.activeRail === "mail" ? "active" : ""}" data-ol-rail="mail" title="Pošta">${ic.mail(18)}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "calendar" ? "active" : ""}" data-ol-rail="calendar" title="Kalendář">${ic.calendar(18)}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "people" ? "active" : ""}" data-ol-rail="people" title="Lidé">${ic.users(18)}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "todo" ? "active" : ""}" data-ol-rail="todo" title="To Do / Úkoly">${ic.check(18, "#0078d4")}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "copilot" ? "active" : ""}" data-ol-rail="copilot" title="Copilot">${ic.copilot(18)}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "onedrive" ? "active" : ""}" data-ol-rail="onedrive" title="OneDrive">${ic.cloud(18, "#0078d4")}</div>
                        <div class="ol-appbar-btn ${s.activeRail === "apps" ? "active" : ""}" data-ol-rail="apps" title="Další aplikace">${ic.apps(17)}</div>
                    </aside>

                    ${this.renderWorkspaceView()}

                    ${s.composeWindowOpen ? this.renderComposeWindow() : ""}
                    ${s.composeWindowOpen && s.composeAppsOpen ? this.renderComposeAppsMenu() : ""}
                    ${s.composeWindowOpen && s.myTemplatesOpen ? this.renderMyTemplatesPanel() : ""}

                    ${s.meetingWindowOpen ? this.renderMeetingWindow() : ""}
                    ${s.selectedCalendarEvent ? this.renderCalendarEventDetails() : ""}
                    ${s.taskWindowOpen ? this.renderTaskWindow() : ""}

                    ${s.optionsModalOpen ? this.renderOptionsModal() : ""}
                    ${s.emailTemplatesModalOpen ? this.renderEmailTemplatesModal() : ""}
                    ${s.autoReplyModalOpen ? this.renderAutoReplyModal() : ""}
                    ${s.bookingsOpen ? this.renderBookingsModal() : ""}
                    ${s.shareCalOpen ? this.renderShareCalModal() : ""}

                    ${s.backstageOpen ? this.renderBackstage() : ""}
                    ${s.saveAsDialogOpen ? this.renderSaveAsDialog() : ""}
                    ${s.helpOpen ? this.renderHelpPanel() : ""}
                </div>

                ${s.ctxMenu.open ? this.renderContextMenu() : ""}
                ${s.dropdown ? this.renderDropdown() : ""}

                <!-- SPODNÍ STAVOVÝ ŘÁDEK -->
                <footer class="ol-statusbar">
                    <div>Položky: ${totalItems} &nbsp;&nbsp; Nepřečteno: ${totalUnread}</div>
                    <div class="ol-statusbar-right">
                        <span>Všechny složky jsou aktuální.</span>
                        <span>Připojený přes poskytovatele: Microsoft Exchange</span>
                        <span class="ol-zoom-ctrl">
                            <span>−</span>
                            <input type="range" id="ol-zoom-range" min="70" max="140" value="${s.zoomLevel}">
                            <span>+</span>
                            <span style="min-width:34px; text-align:right;">${s.zoomLevel} %</span>
                        </span>
                    </div>
                </footer>
            </div>
        `;

        this.bindEvents();
        this.clampOverlays();
    },

    // Ořezání pozice kontextového menu a dropdownů podle skutečného getBoundingClientRect()
    clampOverlays() {
        const popup = this.container.querySelector(".ol-ctx-popup");
        if (popup) {
            const rect = popup.getBoundingClientRect();
            const vw = window.innerWidth;
            const vh = window.innerHeight;
            let left = parseFloat(popup.style.left) || 0;
            let top = parseFloat(popup.style.top) || 0;
            if (left + rect.width > vw - 8) left = Math.max(8, vw - rect.width - 8);
            if (top + rect.height > vh - 8) top = Math.max(8, vh - rect.height - 8);
            popup.style.left = `${left}px`;
            popup.style.top = `${top}px`;
        }
        const dd = this.container.querySelector(".ol-dropdown");
        if (dd) {
            const rect = dd.getBoundingClientRect();
            const vw = window.innerWidth;
            const vh = window.innerHeight;
            let left = parseFloat(dd.style.left) || 0;
            let top = parseFloat(dd.style.top) || 0;
            if (left + rect.width > vw - 8) left = Math.max(8, vw - rect.width - 8);
            if (top + rect.height > vh - 8) top = Math.max(8, vh - rect.height - 8);
            dd.style.left = `${left}px`;
            dd.style.top = `${top}px`;
        }
    },

    // ========================================================================
    // PÁSY KARET – POŠTA & KALENDÁŘ
    // ========================================================================
    renderMailRibbon() {
        const ic = this.icon;
        const s = this.state;
        return `
            <div class="ol-ribbon">
                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-btn-new-mail">
                            ${ic.mailNew(22)}
                            <span>Nový<br>e-mail</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-btn-new-items" data-ol-dd-trigger>
                            ${ic.newItems(22)}
                            <span>Nové<br>položky ▾</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Nové</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <div class="ol-rstack">
                            <button class="ol-rbtn-sm" id="ol-rb-ignore" title="Ignorovat">${ic.ignore(13, "#a4262c")}</button>
                            <button class="ol-rbtn-sm" id="ol-rb-clean" title="Vyčistit">${ic.broom(13, "#323130")} ▾</button>
                            <button class="ol-rbtn-sm" id="ol-rb-junk" title="Nevyžádaná pošta">${ic.junk(13, "#a4262c")} ▾</button>
                        </div>
                        <button class="ol-rbtn-lg" id="ol-btn-del-mail">
                            ${ic.trash(22)}
                            <span>Odstranit</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-btn-archive">
                            ${ic.archive(22, "#107c10")}
                            <span>Archivovat</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Odstranit</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <div class="ol-rstack">
                            <button class="ol-rbtn-sm" data-ol-quick-reply="reply">${ic.reply(13)} Odpovědět</button>
                            <button class="ol-rbtn-sm" data-ol-quick-reply="replyAll">${ic.replyAll(13)} Odpovědět všem</button>
                            <button class="ol-rbtn-sm" data-ol-quick-reply="forward">${ic.forward(13)} Přeposlat</button>
                        </div>
                    </div>
                    <div class="ol-rgroup-title">Odpovědět</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-rb-teams">
                            ${ic.teams(22)}
                            <span>Nasdílet<br>do Teams</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Teams</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-rb-quicksteps">
                            ${ic.bolt(22)}
                            <span>Rychlé<br>kroky ▾</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Rychlé kroky</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg ${s.dropdown?.type === "move" ? "active" : ""}" id="ol-ribbon-rules" data-ol-dd-trigger>
                            ${ic.folderMove(22)}
                            <span>Přesunout<br>▾</span>
                        </button>
                        <button class="ol-rbtn-lg ${s.dropdown?.type === "tags" ? "active" : ""}" id="ol-ribbon-tags" data-ol-dd-trigger>
                            ${ic.flag(22, "#d13438")}
                            <span>Značky<br>▾</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Přesunout & Značky</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <div class="ol-rstack">
                            <button class="ol-rbtn-sm">${ic.users(13)} Nová skupina</button>
                            <button class="ol-rbtn-sm">${ic.related(13)} Procházet skupiny</button>
                        </div>
                    </div>
                    <div class="ol-rgroup-title">Skupiny</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <div class="ol-rstack">
                            <input type="text" id="ol-find-people" placeholder="Hledat lidi" style="height:19px; font-size:11px; padding:0 6px; border:1px solid #8a8886; width:112px; border-radius:2px;">
                            <button class="ol-rbtn-sm" id="ol-rb-addr">${ic.book(13)} Adresář</button>
                            <button class="ol-rbtn-sm ${s.dropdown?.type === "filter" || this.hasActiveAdvFilter() ? "active" : ""}" id="ol-btn-filter-adv" data-ol-dd-trigger>${ic.filter(12)} Filtrovat e-maily ▾</button>
                        </div>
                    </div>
                    <div class="ol-rgroup-title">Najít</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-rb-readaloud">
                            ${ic.speaker(22)}
                            <span>Číst<br>nahlas</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-rb-translate">
                            ${ic.translate(22)}
                            <span>Přeložit<br>▾</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Řeč a jazyk</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-rb-apps">
                            ${ic.apps(22, "#0078d4")}
                            <span>Všechny<br>aplikace</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Aplikace</div>
                </div>
            </div>
        `;
    },

    renderCalendarRibbon() {
        const ic = this.icon;
        const s = this.state;
        return `
            <div class="ol-ribbon">
                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-btn-new-meeting">
                            ${ic.calendar(22, "#323130")}
                            <span>Nová<br>událost</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-btn-new-meeting2">
                            ${ic.users(22, "#0078d4")}
                            <span>Nová<br>schůzka</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-btn-focus-time">
                            ${ic.clock(22, "#605e5c")}
                            <span>Přidat čas na<br>intenzivní práci</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Nové</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-btn-instant-meeting">
                            ${ic.teams(22)}
                            <span>Okamžitá<br>schůzka</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-btn-teams-meeting">
                            ${ic.teams(22)}
                            <span>Schůzka v<br>Teams ▾</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Schůzka Teams</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-cal-today">
                            ${ic.calendar(22, "#0078d4")}
                            <span>Dnes</span>
                        </button>
                        <button class="ol-rbtn-lg" id="ol-cal-next7">
                            ${ic.calendar(22, "#107c10")}
                            <span>Příštích<br>7 dní</span>
                        </button>
                    </div>
                    <div class="ol-rgroup-title">Přejít na</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg ${s.calViewMode === "day" ? "active" : ""}" data-ol-calview="day">${ic.calendar(20, "#323130")}<span>Den</span></button>
                        <button class="ol-rbtn-lg ${s.calViewMode === "workweek" ? "active" : ""}" data-ol-calview="workweek">${ic.calendar(20, "#323130")}<span>Pracovní<br>týden</span></button>
                        <button class="ol-rbtn-lg ${s.calViewMode === "week" ? "active" : ""}" data-ol-calview="week">${ic.calendar(20, "#0078d4")}<span>Týden</span></button>
                        <button class="ol-rbtn-lg ${s.calViewMode === "month" ? "active" : ""}" data-ol-calview="month">${ic.calendar(20, "#323130")}<span>Měsíc</span></button>
                    </div>
                    <div class="ol-rgroup-title">Uspořádat</div>
                </div>

                <div class="ol-rgroup">
                    <div class="ol-rgroup-content">
                        <button class="ol-rbtn-lg" id="ol-btn-add-cal">${ic.calendar(22, "#107c10")}<span>Přidat<br>kalendář ▾</span></button>
                        <button class="ol-rbtn-lg ${s.shareCalOpen ? "active" : ""}" id="ol-btn-share-cal">${ic.share(20, "#0078d4")}<span>Sdílet<br>kalendář ▾</span></button>
                        <button class="ol-rbtn-lg ${s.bookingsOpen ? "active" : ""}" id="ol-btn-bookings">${ic.bookings(22)}<span>Bookings<br>stránka ▾</span></button>
                    </div>
                    <div class="ol-rgroup-title">Spravovat kalendáře</div>
                </div>
            </div>
        `;
    },

    // Plovoucí rozbalovací nabídky (Značky, Přesunout, Filtrovat, Připojit, Nové položky, Řazení)
    renderDropdown() {
        const s = this.state;
        const dd = s.dropdown;
        if (!dd) return "";
        const ic = this.icon;
        const activeMail = this.findMail(s.selectedMailId) || this.currentMails()[0] || null;
        let inner = "";

        if (dd.type === "tags") {
            inner = `
                <div class="ol-dropdown-head">Zařadit do kategorií</div>
                <div class="ol-dropdown-item" data-ol-cat="clear"><span>Vymazat všechny kategorie</span></div>
                ${this.categoriesList.map(c => `
                    <div class="ol-dropdown-item" data-ol-cat="${c.name}|${c.color}|${c.bg}">
                        <span class="ol-cat-box" style="background:${c.swatch};"></span>
                        <span>${c.name}</span>
                    </div>
                `).join("")}
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-head">Zpracovat</div>
                <div class="ol-dropdown-item" data-ol-follow="today">${ic.flag(14, "#d13438")}<span>Dnes</span></div>
                <div class="ol-dropdown-item" data-ol-follow="tomorrow">${ic.flag(14, "#d13438")}<span>Zítra</span></div>
                <div class="ol-dropdown-item" data-ol-follow="week">${ic.flag(14, "#d13438")}<span>Tento týden</span></div>
                <div class="ol-dropdown-item" data-ol-follow="reminder">${ic.bell(14, "#323130")}<span>Přidat připomenutí...</span></div>
                <div class="ol-dropdown-item" data-ol-follow="done">${ic.flagDone(14, "#107c10")}<span>Označit jako splněné</span></div>
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-dd-act="toggle-read">${ic.mail(14, "#0078d4")}<span>${activeMail?.unread ? "Označit jako přečtené" : "Označit jako nepřečtené"}</span></div>
            `;
        } else if (dd.type === "move") {
            inner = `
                <div class="ol-dropdown-head">Přesunout do složky</div>
                ${["Doručená pošta", "Archiv", "Automatizace", "Reporting & BI", "Archiv projektů", "Fakturace_2026", "Odstraněná pošta"].map(fn => `
                    <div class="ol-dropdown-item" data-ol-move="${this.escapeHtml(fn)}">${ic.folder(14, "#0078d4")}<span>${this.escapeHtml(fn)}</span></div>
                `).join("")}
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-rule="create_rule">${ic.rules(14, "#0078d4")}<span>Vytvořit pravidlo...</span></div>
                <div class="ol-dropdown-item" data-ol-rule="manage_rules">${ic.settings(14, "#323130")}<span>Spravovat pravidla a upozornění...</span></div>
            `;
        } else if (dd.type === "filter") {
            const af = s.advFilters;
            inner = `
                <div class="ol-dropdown-head">Filtrovat e-maily</div>
                <div class="ol-dropdown-item ${af.unread ? "checked" : ""}" data-ol-advf="unread"><span>${af.unread ? "✓" : "○"}</span><span>Nepřečtené</span></div>
                <div class="ol-dropdown-item ${af.hasAttachments ? "checked" : ""}" data-ol-advf="hasAttachments"><span>${af.hasAttachments ? "✓" : "○"}</span><span>Má přílohy</span></div>
                <div class="ol-dropdown-item ${af.categorized ? "checked" : ""}" data-ol-advf="categorized"><span>${af.categorized ? "✓" : "○"}</span><span>Zařazené do kategorií</span></div>
                <div class="ol-dropdown-item ${af.flagged ? "checked" : ""}" data-ol-advf="flagged"><span>${af.flagged ? "✓" : "○"}</span><span>Označené příznakem</span></div>
                <div class="ol-dropdown-item ${af.important ? "checked" : ""}" data-ol-advf="important"><span>${af.important ? "✓" : "○"}</span><span>Důležité</span></div>
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-advf="reset">${ic.broom(14, "#605e5c")}<span>Vymazat filtry</span></div>
            `;
        } else if (dd.type === "attach") {
            inner = `
                <div class="ol-dropdown-head">Nedávné soubory (OneDrive)</div>
                <div class="ol-dropdown-item" data-ol-attach="Rozpocet_projektu_2026.xlsx">${ic.file(14, "#107c10")}<span>Rozpocet_projektu_2026.xlsx</span></div>
                <div class="ol-dropdown-item" data-ol-attach="Prezentace_strategicke_cile.pptx">${ic.file(14, "#d83b01")}<span>Prezentace_strategicke_cile.pptx</span></div>
                <div class="ol-dropdown-item" data-ol-attach="Navrh_smlouvy.docx">${ic.file(14, "#0078d4")}<span>Navrh_smlouvy.docx</span></div>
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-attach="Lokalni_dokument.pdf">${ic.folder(14, "#ca5010")}<span>Procházet tento počítač...</span></div>
            `;
        } else if (dd.type === "newitems") {
            inner = `
                <div class="ol-dropdown-item" data-ol-dd-act="new-mail">${ic.mail(14, "#0078d4")}<span>E-mailová zpráva</span></div>
                <div class="ol-dropdown-item" data-ol-dd-act="new-meeting">${ic.calendar(14, "#0078d4")}<span>Schůzka</span></div>
                <div class="ol-dropdown-item" data-ol-dd-act="new-task">${ic.tasks(14, "#0078d4")}<span>Úkol</span></div>
            `;
        } else if (dd.type === "sort") {
            inner = `
                <div class="ol-dropdown-head">Seřadit podle</div>
                <div class="ol-dropdown-item ${s.sortBy === "date" ? "checked" : ""}" data-ol-sort="date"><span>${s.sortBy === "date" ? "✓" : ""}</span><span>Datum</span></div>
                <div class="ol-dropdown-item ${s.sortBy === "sender" ? "checked" : ""}" data-ol-sort="sender"><span>${s.sortBy === "sender" ? "✓" : ""}</span><span>Od</span></div>
                <div class="ol-dropdown-item ${s.sortBy === "subject" ? "checked" : ""}" data-ol-sort="subject"><span>${s.sortBy === "subject" ? "✓" : ""}</span><span>Předmět</span></div>
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-sort="toggleDir"><span>${s.sortDir === "desc" ? "↓ Nejnovější nahoře" : "↑ Nejstarší nahoře"}</span></div>
            `;
        } else if (dd.type === "signature") {
            inner = `
                <div class="ol-dropdown-item" data-ol-dd-act="insert-sig">${ic.signature(14)}<span>Jana Testovací (výchozí)</span></div>
                <div class="ol-dropdown-sep"></div>
                <div class="ol-dropdown-item" data-ol-dd-act="open-sig-opts">${ic.settings(14)}<span>Podpisy...</span></div>
            `;
        } else if (dd.type === "loop") {
            inner = `
                <div class="ol-dropdown-head">Součásti Loop</div>
                <div class="ol-dropdown-item" data-ol-dd-act="insert-loop-list">${ic.tasks(14, "#464eb8")}<span>Seznam úkolů</span></div>
                <div class="ol-dropdown-item" data-ol-dd-act="insert-loop-notes">${ic.file(14, "#464eb8")}<span>Poznámky ze schůzky</span></div>
                <div class="ol-dropdown-item" data-ol-dd-act="insert-loop-table">${ic.catGrid(13)}<span>Tabulka</span></div>
            `;
        }

        return `<div class="ol-dropdown" style="left:${dd.x}px; top:${dd.y}px;">${inner}</div>`;
    },

    // ========================================================================
    // 4-SLOUPCOVÝ POHLED POŠTY
    // ========================================================================
    renderMailView() {
        const s = this.state;
        const ic = this.icon;
        const visibleMails = this.getFilteredMails();
        const activeMail = this.findMail(s.selectedMailId);
        const groups = ["Dnes", "Včera", "Minulý týden", "Před dvěma týdny", "Před třemi týdny"];
        const sortLabelMap = { date: "Datum", sender: "Od", subject: "Předmět" };
        const afLabels = {
            unread: "Nepřečtené",
            hasAttachments: "Má přílohy",
            categorized: "S kategorií",
            flagged: "S příznakem",
            important: "Důležité"
        };
        const activeAfKeys = Object.keys(s.advFilters).filter(k => s.advFilters[k]);

        return `
            <!-- 1. Strom složek -->
            <aside class="ol-folderpane">
                <div class="ol-fsection-head" data-ol-fsec="fav"><span>${s.favOpen ? "∨" : "›"}</span> Oblíbené</div>
                ${s.favOpen ? `<div class="ol-fitem ${s.activeFolder === "Odeslaná pošta" ? "active" : ""}" data-ol-folder="Odeslaná pošta"><span class="ol-fname"><span class="ol-fchev-spacer"></span>Odeslaná pošta</span></div>` : ""}

                <div class="ol-fsection-head" style="margin-top:8px;" data-ol-fsec="acc"><span>${s.accOpen ? "∨" : "›"}</span> jana.testovaci@firma-priklad...</div>
                ${s.accOpen ? s.folders.map(f => this.renderFolderRow(f)).join("") : ""}
            </aside>

            <!-- 2. Seznam zpráv -->
            <section class="ol-msglist">
                <div class="ol-msglist-header">
                    <div class="ol-pivots">
                        <div class="ol-pivot ${s.mailFilter === "all" ? "active" : ""}" data-ol-filter="all">Všechny</div>
                        <div class="ol-pivot ${s.mailFilter === "unread" ? "active" : ""}" data-ol-filter="unread">Nepřečtené</div>
                    </div>
                    <div class="ol-msglist-tools">
                        <button class="ol-list-filter-btn ${s.dropdown?.type === "filter" || activeAfKeys.length ? "active" : ""}" id="ol-list-filter-btn" data-ol-dd-trigger title="Filtrovat e-maily">
                            ${ic.filter(12)} <span>Filtrovat ▾</span>
                        </button>
                        <div class="ol-sort-label" id="ol-sort-btn" data-ol-dd-trigger>Podle: ${sortLabelMap[s.sortBy]} ${s.sortDir === "desc" ? "↓" : "↑"}</div>
                    </div>
                </div>

                ${(activeAfKeys.length || s.searchTerm) ? `
                    <div class="ol-active-filters">
                        ${s.searchTerm ? `<span class="ol-filter-chip">Hledání: ${this.escapeHtml(s.searchTerm)} <button data-ol-clear-search="1">✕</button></span>` : ""}
                        ${activeAfKeys.map(k => `<span class="ol-filter-chip">${afLabels[k]} <button data-ol-rm-advf="${k}">✕</button></span>`).join("")}
                    </div>
                ` : ""}

                <div class="ol-msglist-scroll">
                    ${visibleMails.length === 0 ? `<div class="ol-msglist-empty">Žádné zprávy neodpovídají aktuálnímu filtru.</div>` : ""}
                    ${groups.map(g => {
                        const rows = visibleMails.filter(m => m.group === g);
                        if (!rows.length) return "";
                        const collapsed = s.collapsedGroups.includes(g);
                        return `
                            <div class="ol-group-bar" data-ol-group="${g}"><span>${collapsed ? "›" : "∨"}</span> ${g}</div>
                            ${collapsed ? "" : rows.map(m => `
                                <div class="ol-msg-row ${m.unread ? "unread" : ""} ${s.selectedMailId === m.id ? "selected" : ""}" data-ol-mail="${m.id}">
                                    <div class="ol-msg-hover-acts">
                                        <button class="ol-hover-act" data-ol-hact="toggle-read" data-ol-mid="${m.id}" title="${m.unread ? "Označit jako přečtené" : "Označit jako nepřečtené"}">${ic.mail(13)}</button>
                                        <button class="ol-hover-act" data-ol-hact="flag" data-ol-mid="${m.id}" title="Zpracovat příznakem">${ic.flag(13, m.flag === "followup" ? "#d13438" : "#605e5c")}</button>
                                        <button class="ol-hover-act danger" data-ol-hact="delete" data-ol-mid="${m.id}" title="Odstranit">${ic.trash(13)}</button>
                                    </div>
                                    <div class="ol-msg-top">
                                        <span class="ol-msg-sender">${this.escapeHtml(m.sender)}</span>
                                        <span class="ol-msg-badges">
                                            ${m.hasAttachments ? ic.attach(12, "#605e5c") : ""}
                                            ${m.important ? `<span style="color:#d13438; font-weight:700; font-size:12px;">!</span>` : ""}
                                            ${m.flag === "done" ? ic.flagDone(12, "#107c10") : ""}
                                            ${m.flag === "followup" ? ic.flag(12, "#d13438") : ""}
                                        </span>
                                    </div>
                                    <div class="ol-msg-sub">
                                        <span class="ol-msg-sub-text">${this.escapeHtml(m.subject)}</span>
                                        <span class="ol-msg-time">${this.escapeHtml(m.time)}</span>
                                    </div>
                                    ${m.category ? `<div class="ol-cat-tag" style="border-left-color:${m.category.color}; background:${m.category.bg};">${this.escapeHtml(m.category.name)}</div>` : ""}
                                </div>
                            `).join("")}
                        `;
                    }).join("")}
                </div>
            </section>

            <!-- 3. Podokno čtení -->
            <section class="ol-readpane" style="font-size:${Math.round(12 * s.zoomLevel / 100)}px;">
                ${!activeMail ? `
                    <div class="ol-read-empty">
                        <svg viewBox="0 0 64 44" fill="none"><rect x="2" y="2" width="60" height="40" stroke="#8a8886" stroke-width="2"/><path d="M2 4l30 22L62 4" stroke="#8a8886" stroke-width="2"/></svg>
                        <div style="font-size:15px; color:#605e5c;">Vyberte položku, kterou si chcete přečíst.</div>
                        <div style="color:#0078d4; font-size:12px; margin-top:6px; cursor:pointer;" id="ol-show-preview-link">
                            Sem klikněte, pokud chcete, aby se vždy zobrazoval náhled zpráv.
                        </div>
                    </div>
                ` : `
                    <div class="ol-read-content">
                        <div class="ol-read-subject">
                            <span>${this.escapeHtml(activeMail.subject)}</span>
                            <span style="background:#0078d4; color:white; padding:4px 6px; border-radius:3px; display:inline-flex;">${ic.mail(14, "#fff")}</span>
                        </div>

                        <div class="ol-read-meta">
                            <div class="ol-read-avatar" style="background:${activeMail.avatarColor}">${this.escapeHtml(activeMail.initials)}</div>
                            <div style="min-width:0;">
                                <div style="font-size:13px; color:#201f1e;">${this.escapeHtml(activeMail.sender)} &lt;${this.escapeHtml(activeMail.email)}&gt;</div>
                                <div style="font-size:11.5px; color:#605e5c; margin-top:2px;">Komu &nbsp; Jana Testovací</div>
                            </div>
                            <div class="ol-read-actions">
                                <button class="ol-read-actbtn" id="ol-rp-react" title="Reagovat">👍</button>
                                <button class="ol-read-actbtn" data-ol-quick-reply="reply" title="Odpovědět">${ic.reply(15)}</button>
                                <button class="ol-read-actbtn" data-ol-quick-reply="replyAll" title="Odpovědět všem">${ic.replyAll(15)}</button>
                                <button class="ol-read-actbtn" data-ol-quick-reply="forward" title="Přeposlat">${ic.forward(15)}</button>
                                <button class="ol-read-actbtn" id="ol-rp-archive" title="Archivovat">${ic.archive(14, "#107c10")}</button>
                            </div>
                        </div>

                        ${activeMail.category ? `<div class="ol-cat-tag" style="margin-bottom:8px; border-left-color:${activeMail.category.color}; background:${activeMail.category.bg};">${this.escapeHtml(activeMail.category.name)}</div>` : ""}

                        <div class="ol-infobar">
                            Pokud se vyskytly potíže se zobrazením této zprávy, kliknutím sem ji zobrazíte ve webovém prohlížeči.<br>
                            Za účelem ochrany vašeho soukromí zabránila aplikace Outlook stažení některých obrázků v této zprávě.
                        </div>
                        <div class="ol-translate-links">
                            <button id="ol-rp-translate">${ic.translate(14)} Přeložit zprávu do: Čeština</button>
                            <button id="ol-rp-never-translate">Nikdy nepřekládat z: Angličtina</button>
                        </div>

                        ${s.translatedIds[activeMail.id] ? `<div class="ol-infobar" style="border-left-color:#107c10; background:#dff6dd;">Zpráva je zobrazena v jazyce Čeština (simulovaný překlad).</div>` : ""}

                        <div style="font-size:1.04em; line-height:1.55; color:#201f1e; padding-top:8px; border-top:1px solid #edebe9;">
                            ${activeMail.body}
                        </div>
                    </div>
                `}
            </section>

            <!-- 4. Pravý postranní panel s mini-kalendářem a agendou -->
            <aside class="ol-todopane">
                ${this.renderMiniCalendar("říjen 2026", 19, true)}

                <div class="ol-agenda-group">Dnes</div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">Celý den</div>
                    <div class="ol-agenda-card" data-ol-calendar-event="Práce z domova (VPN)" data-ol-event-time="Celý den" data-ol-event-date="Dnes"><strong>Práce z domova (VPN)</strong></div>
                </div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">11:00</div>
                    <div class="ol-agenda-card yellow-solid" data-ol-calendar-event="AkademiaPlus" data-ol-event-time="11:00" data-ol-event-date="Dnes">AkademiaPlus</div>
                </div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">13:05</div>
                    <div class="ol-agenda-card" data-ol-calendar-event="Porada oddělení" data-ol-event-time="13:05" data-ol-event-date="Dnes"><strong>Porada oddělení</strong><br><span style="color:#605e5c;">Schůzka Microsoft Teams</span></div>
                </div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">15:00</div>
                    <div class="ol-agenda-card" data-ol-calendar-event="Nasazení na testovací prostředí" data-ol-event-time="15:00" data-ol-event-date="Dnes"><strong>Nasazení na testovací...</strong><br><span style="color:#605e5c;">Schůzka Microsoft Teams</span></div>
                </div>

                <div class="ol-agenda-group">Zítra</div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">Celý den</div>
                    <div class="ol-agenda-card" data-ol-calendar-event="Práce z domova (VPN)" data-ol-event-time="Celý den" data-ol-event-date="Zítra"><strong>Práce z domova (VPN)</strong></div>
                </div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">9:05</div>
                    <div class="ol-agenda-card" data-ol-calendar-event="Analytici CRM - řešitelská schůzka" data-ol-event-time="9:05" data-ol-event-date="Zítra"><strong>Analytici CRM - řešitelská...</strong><br><span style="color:#605e5c;">Schůzka Microsoft Teams</span></div>
                </div>
                <div class="ol-agenda-row">
                    <div class="ol-agenda-time">10:05</div>
                    <div class="ol-agenda-card yellow-solid" data-ol-calendar-event="Knihovna Online" data-ol-event-time="10:05" data-ol-event-date="Zítra">Knihovna Online</div>
                </div>
            </aside>
        `;
    },

    renderMiniCalendar(monthLabel, todayNum = null, highlightWeek = false) {
        const rows = monthLabel.startsWith("říjen")
            ? [
                { wk: 40, days: [[28, 1], [29, 1], [30, 1], [1], [2], [3], [4]] },
                { wk: 41, days: [[5], [6], [7], [8], [9], [10], [11]] },
                { wk: 42, days: [[12], [13], [14], [15], [16], [17], [18]] },
                { wk: 43, days: [[19], [20], [21], [22], [23], [24], [25]], active: highlightWeek },
                { wk: 44, days: [[26], [27], [28], [29], [30], [31], [1, 1]] }
            ]
            : [
                { wk: 44, days: [[26, 1], [27, 1], [28, 1], [29, 1], [30, 1], [31, 1], [1]] },
                { wk: 45, days: [[2], [3], [4], [5], [6], [7], [8]] },
                { wk: 46, days: [[9], [10], [11], [12], [13], [14], [15]] },
                { wk: 47, days: [[16], [17], [18], [19], [20], [21], [22]] },
                { wk: 48, days: [[23], [24], [25], [26], [27], [28], [29]] },
                { wk: 49, days: [[30], [1, 1], [2, 1], [3, 1], [4, 1], [5, 1], [6, 1]] }
            ];
        return `
            <div class="ol-minical-header">
                <button class="ol-minical-nav" data-ol-cal-shift="-1">‹</button>
                <span>${monthLabel}</span>
                <button class="ol-minical-nav" data-ol-cal-shift="1">›</button>
            </div>
            <table class="ol-minical-table">
                <thead><tr><th>#</th><th>PO</th><th>ÚT</th><th>ST</th><th>ČT</th><th>PÁ</th><th>SO</th><th>NE</th></tr></thead>
                <tbody>
                    ${rows.map(r => `
                        <tr ${r.active ? 'style="background:#cde6f7;"' : ""}>
                            <td class="wknum">${r.wk}</td>
                            ${r.days.map(([d, muted]) => `<td class="${muted ? "muted" : ""} ${!muted && d === todayNum ? "today" : ""}">${d}</td>`).join("")}
                        </tr>
                    `).join("")}
                </tbody>
            </table>
        `;
    },

    // ========================================================================
    // POHLED KALENDÁŘE (112411.png)
    // ========================================================================
    renderCalendarView() {
        const s = this.state;
        const ic = this.icon;
        const baseStart = 19 + s.calWeekOffset * 7;
        const allDays = [
            { name: "pondělí", num: baseStart, icon: ic.home(13), active: s.calWeekOffset === 0, isWeekend: false },
            { name: "úterý", num: baseStart + 1, icon: ic.home(13), active: false, isWeekend: false },
            { name: "středa", num: baseStart + 2, icon: ic.home(13), active: false, isWeekend: false },
            { name: "čtvrtek", num: baseStart + 3, icon: ic.office(13), active: false, isWeekend: false },
            { name: "pátek", num: baseStart + 4, icon: ic.home(13), active: false, isWeekend: false },
            { name: "sobota", num: baseStart + 5, icon: "", active: false, isWeekend: true },
            { name: "neděle", num: baseStart + 6, icon: "", active: false, isWeekend: true }
        ];
        const days = s.calViewMode === "day"
            ? [allDays[0]]
            : s.calViewMode === "workweek"
                ? allDays.slice(0, 5)
                : allDays;
        const hours = ["6:00", "7:00", "8:00", "9:00", "10:00", "11:00", "12:00", "13:00", "14:00", "15:00"];
        const modeClass = s.calViewMode === "day" ? "day-mode" : s.calViewMode === "workweek" ? "workweek-mode" : "";
        const modeLabel = { day: "Den", workweek: "Pracovní týden", week: "Týden", month: "Měsíc" }[s.calViewMode];
        const rangeTitle = s.calWeekOffset === 0
            ? (s.calViewMode === "month" ? "říjen 2026" : "19 – 25. října 2026")
            : (s.calWeekOffset > 0 ? `Týden +${s.calWeekOffset} (říjen/listopad 2026)` : `Týden ${s.calWeekOffset} (říjen 2026)`);

        return `
            <div class="ol-calview">
                <aside class="ol-cal-sidebar">
                    ${this.renderMiniCalendar("říjen 2026", 19, true)}
                    ${this.renderMiniCalendar("listopad 2026", null, false)}

                    <div style="margin-top:10px; font-weight:600; font-size:11.5px; color:#323130;">∨ Vlastní kalendáře</div>
                    <label class="ol-cal-chk primary"><input type="checkbox" data-ol-calchk="primary" ${s.calChecks.primary ? "checked" : ""}> Kalendář</label>
                    <label class="ol-cal-chk"><input type="checkbox" data-ol-calchk="birthdays" ${s.calChecks.birthdays ? "checked" : ""}> Narozeniny</label>
                    <div style="margin-top:10px; font-weight:600; font-size:11.5px; color:#323130;">∨ Týmy</div>
                    <label class="ol-cal-chk"><input type="checkbox" data-ol-calchk="team" ${s.calChecks.team ? "checked" : ""}> Tým: Eva Vzorová</label>
                </aside>

                <section class="ol-cal-main">
                    <div class="ol-cal-top-nav">
                        <button class="ol-form-btn" id="ol-cal-today-btn">Dnes</button>
                        <button class="ol-form-btn" data-ol-cal-shift="-1">‹</button>
                        <button class="ol-form-btn" data-ol-cal-shift="1">›</button>
                        <span style="font-size:16px; font-weight:600; color:#201f1e;">${rangeTitle}</span>
                        <span style="margin-left:auto; font-size:12px; display:inline-flex; align-items:center; gap:5px; color:#323130;">${ic.calendar(14)} ${modeLabel}</span>
                    </div>

                    ${s.calViewMode === "month" ? `
                        <div class="ol-cal-monthgrid">
                            ${["PO", "ÚT", "ST", "ČT", "PÁ", "SO", "NE"].map(d => `<div class="ol-cal-monthhead">${d}</div>`).join("")}
                            ${Array.from({ length: 35 }, (_, idx) => {
                                const dayNum = idx < 3 ? 28 + idx : idx - 2;
                                const isMuted = idx < 3 || dayNum > 31;
                                const display = dayNum > 31 ? dayNum - 31 : dayNum;
                                const isToday = !isMuted && display === 19;
                                return `
                                    <div class="ol-cal-monthcell ${isMuted ? "muted" : ""} ${isToday ? "today" : ""}" data-ol-cal-cell="10:00">
                                        <div style="font-weight:${isToday ? "700" : "400"}; margin-bottom:2px;">${display}</div>
                                        ${!isMuted && display === 19 ? `<div class="ol-cal-block rose" data-ol-calendar-event="Porada oddělení" data-ol-event-time="13:00" data-ol-event-date="pondělí 19. října 2026" style="height:auto;">13:00 Porada</div>` : ""}
                                        ${!isMuted && display === 21 ? `<div class="ol-cal-block green" data-ol-calendar-event="REVIZE - kontrola norem" data-ol-event-time="13:00" data-ol-event-date="středa 21. října 2026" style="height:auto;">13:00 Revize</div>` : ""}
                                    </div>
                                `;
                            }).join("")}
                        </div>
                    ` : `
                        <div class="ol-cal-weekgrid ${modeClass}">
                            <div style="border-bottom:1px solid #e1dfdd;"></div>
                            ${days.map(d => `
                                <div class="ol-cal-dayhead ${d.active ? "active-day" : ""}">
                                    <div class="ol-cal-dayname">${d.name}</div>
                                    <div class="ol-cal-daynum"><span><strong>${d.num}</strong></span><span>${d.icon}</span></div>
                                </div>
                            `).join("")}

                            <div style="font-size:10px; color:#605e5c; text-align:right; padding:4px;">Celý</div>
                            ${s.calViewMode === "week" ? `
                                <div class="ol-cal-allday-banner" style="grid-column: 2 / 6;">← Od data: 16. X. &nbsp;&nbsp; Práce z domova (VPN)</div>
                                <div style="border-left:1px solid #e1dfdd;"></div>
                                <div class="ol-cal-allday-banner" style="grid-column: 7 / 9;">Práce z domova (VPN) →</div>
                            ` : `
                                <div class="ol-cal-allday-banner" style="grid-column: 2 / -1;">Práce z domova (VPN)</div>
                            `}

                            ${hours.map(h => `
                                <div style="font-size:10px; color:#605e5c; text-align:right; padding:3px 5px; border-bottom:1px solid #edebe9;">${h}</div>
                                ${days.map((d, idx) => `
                                    <div class="ol-cal-slot ${d.isWeekend ? "dotted" : ""} ${d.active ? "active-col" : ""}" data-ol-cal-cell="${h}">
                                        ${s.calChecks.primary && idx === 0 && h === "11:00" ? `<div class="ol-cal-block yellow" data-ol-calendar-event="AkademiaPlus" data-ol-event-time="11:00" data-ol-event-date="pondělí 19. října 2026"><strong>AkademiaPlus</strong></div>` : ""}
                                        ${s.calChecks.primary && idx === 0 && h === "13:00" ? `<div class="ol-cal-block rose" data-ol-calendar-event="Porada oddělení" data-ol-event-time="13:00" data-ol-event-date="pondělí 19. října 2026"><strong>Porada oddělení</strong><br>Schůzka Teams</div>` : ""}
                                        ${s.calChecks.primary && idx === 1 && h === "9:00" ? `<div class="ol-cal-block rose" data-ol-calendar-event="Analytici CRM" data-ol-event-time="9:00" data-ol-event-date="úterý 20. října 2026"><strong>Analytici CRM</strong></div>` : ""}
                                        ${s.calChecks.primary && idx === 1 && h === "10:00" ? `<div class="ol-cal-block yellow" data-ol-calendar-event="Knihovna Online" data-ol-event-time="10:00" data-ol-event-date="úterý 20. října 2026"><strong>Knihovna Online</strong></div>` : ""}
                                        ${s.calChecks.primary && idx === 2 && h === "10:00" ? `<div class="ol-cal-block rose" data-ol-calendar-event="PROJEKT PHOENIX" data-ol-event-time="10:00" data-ol-event-date="středa 21. října 2026"><strong>PROJEKT PHOENIX</strong><br>Eva Vzorová</div>` : ""}
                                        ${s.calChecks.primary && idx === 2 && h === "11:00" ? `<div class="ol-cal-block yellow" data-ol-calendar-event="Angličtina" data-ol-event-time="11:00" data-ol-event-date="středa 21. října 2026"><strong>Angličtina</strong></div>` : ""}
                                        ${s.calChecks.primary && idx === 2 && h === "13:00" ? `<div class="ol-cal-block green" data-ol-calendar-event="REVIZE - kontrola norem" data-ol-event-time="13:00" data-ol-event-date="středa 21. října 2026"><strong>REVIZE - kontrola norem</strong></div>` : ""}
                                        ${s.calChecks.primary && idx === 4 && h === "8:00" ? `<div class="ol-cal-block rose" data-ol-calendar-event="Workshop" data-ol-event-time="8:00" data-ol-event-date="pátek 23. října 2026"><strong>Workshop</strong></div>` : ""}
                                        ${s.calChecks.team && idx === 3 && h === "10:00" ? `<div class="ol-cal-block" style="background:#deecf9; border-left:4px solid #0078d4;"><strong>Eva: Konzultace BI</strong></div>` : ""}
                                        ${s.calChecks.birthdays && idx === 3 && h === "7:00" ? `<div class="ol-cal-block" style="background:#efebf7; border-left:4px solid #8764b8;">Narozeniny: Tomáš M.</div>` : ""}
                                    </div>
                                `).join("")}
                            `).join("")}
                        </div>
                    `}
                </section>
            </div>
        `;
    },

    renderBookingsModal() {
        const ic = this.icon;
        return `
            <div class="ol-modal-layer" style="z-index:1350;">
                <div class="ol-dialog-frame" style="width:520px;">
                    <div class="ol-dialog-top">
                        <span style="display:inline-flex;align-items:center;gap:6px;">${ic.bookings(15)} <strong>Bookings s vámi</strong></span>
                        <span style="cursor:pointer;" id="ol-close-bookings">✕</span>
                    </div>
                    <div style="padding:18px 22px; background:#fafafa;">
                        <p style="font-size:12.5px; color:#323130; margin-bottom:12px;">Sdílejte svou osobní rezervační stránku, aby si kolegové mohli snadno vybrat volný termín konzultace.</p>
                        <div style="background:#ffffff; border:1px solid #d2d0ce; padding:12px; border-radius:4px; margin-bottom:12px;">
                            <div style="font-weight:600; color:#201f1e;">Konzultace – 30 min (Microsoft Teams)</div>
                            <div style="font-size:11.5px; color:#605e5c; margin-top:4px;">Po–Pá, 9:00–16:00 • Automaticky respektuje váš kalendář</div>
                            <div style="margin-top:8px; font-size:11.5px; color:#0078d4;">https://bookings.example.com/jana.testovaci/30min</div>
                        </div>
                        <div style="display:flex; justify-content:flex-end; gap:8px;">
                            <button class="ol-pill-btn primary" id="ol-copy-bookings">Kopírovat odkaz</button>
                            <button class="ol-pill-btn" id="ol-close-bookings2">Zavřít</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
    },

    renderShareCalModal() {
        const s = this.state;
        const ic = this.icon;
        return `
            <div class="ol-modal-layer" style="z-index:1350;">
                <div class="ol-dialog-frame" style="width:480px;">
                    <div class="ol-dialog-top">
                        <span style="display:inline-flex;align-items:center;gap:6px;">${ic.share(14)} <strong>Sdílet kalendář</strong></span>
                        <span style="cursor:pointer;" id="ol-close-sharecal">✕</span>
                    </div>
                    <div style="padding:18px 22px; background:#fafafa;">
                        <div style="margin-bottom:10px;">
                            <label style="display:block; font-size:11.5px; font-weight:600; margin-bottom:4px;">Komu nasdílet:</label>
                            <input type="text" id="ol-sharecal-email" value="${this.escapeHtml(s.shareCalEmail)}" style="width:100%; padding:5px 8px; border:1px solid #8a8886; border-radius:2px;">
                        </div>
                        <div style="margin-bottom:14px;">
                            <label style="display:block; font-size:11.5px; font-weight:600; margin-bottom:4px;">Oprávnění:</label>
                            <select id="ol-sharecal-perm" style="width:100%; padding:5px 8px; border:1px solid #8a8886; border-radius:2px;">
                                ${["Zobrazit pouze informaci, kdy mám volno", "Zobrazit názvy a místa", "Zobrazit všechny podrobnosti", "Může upravovat"].map(o => `<option ${s.shareCalPerm === o ? "selected" : ""}>${o}</option>`).join("")}
                            </select>
                        </div>
                        <div style="display:flex; justify-content:flex-end; gap:8px;">
                            <button class="ol-pill-btn primary" id="ol-confirm-sharecal">Sdílet</button>
                            <button class="ol-pill-btn" id="ol-close-sharecal2">Zrušit</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
    },

    renderCalendarEventDetails() {
        const event = this.state.selectedCalendarEvent;
        const ic = this.icon;
        return `
            <div class="ol-modal-layer">
                <section class="ol-win-frame" role="dialog" aria-modal="true">
                    <header class="ol-titlebar">
                        <div class="ol-titlebar-left">
                            ${ic.calendar(15, "#fff")}
                            <span class="ol-titlebar-title">${this.escapeHtml(event.title)} - Schůzka</span>
                        </div>
                        <div class="ol-win-controls"><button class="ol-win-btn close" id="ol-close-calendar-event">✕</button></div>
                    </header>
                    <nav class="ol-menubar">
                        <div class="ol-menubar-left">
                            <div class="ol-menu-item file-btn">Soubor</div>
                            <div class="ol-menu-item active">Schůzka</div>
                            <div class="ol-menu-item">Vložení</div>
                            <div class="ol-menu-item">Nápověda</div>
                        </div>
                        <div class="ol-menubar-right"><span class="ol-copilot-pill">${ic.copilot(14)} Copilot ▾</span></div>
                    </nav>
                    <div class="ol-ribbon">
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg" id="ol-ev-open-cal">${ic.calendar(20, "#0078d4")}<span>Otevřít<br>kalendář</span></button>
                            </div>
                            <div class="ol-rgroup-title">Akce</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg">${ic.bell(20, "#323130")}<span>Připomenutí</span></button>
                                <button class="ol-rbtn-lg">${ic.repeat(20, "#323130")}<span>Opakování</span></button>
                            </div>
                            <div class="ol-rgroup-title">Možnosti</div>
                        </div>
                    </div>
                    <div style="flex:1; overflow:auto; padding:24px 32px; color:#201f1e;">
                        <h1 style="font-size:22px; font-weight:400; margin-bottom:22px;">${this.escapeHtml(event.title)}</h1>
                        <div style="max-width:760px; border-top:1px solid #edebe9;">
                            <div class="ol-field-line"><span style="width:118px; color:#605e5c;">Datum</span><span>${this.escapeHtml(event.date)}</span></div>
                            <div class="ol-field-line"><span style="width:118px; color:#605e5c;">Čas</span><span>${this.escapeHtml(event.time)}</span></div>
                            <div class="ol-field-line"><span style="width:118px; color:#605e5c;">Kalendář</span><span>Jana Testovací</span></div>
                        </div>
                    </div>
                </section>
            </div>
        `;
    },

    // ========================================================================
    // KONTEXTOVÉ MENU PRAVÉHO TLAČÍTKA MYŠI (114101, 114230, 114547, 115047)
    // ========================================================================
    renderContextMenu() {
        const cm = this.state.ctxMenu;
        const ic = this.icon;
        const targetMail = this.findMail(cm.mailId) || this.currentMails()[0] || this.state.mails[0];
        const moveFolders = ["Doručená pošta", "Archiv", "Automatizace", "Reporting & BI", "Archiv projektů", "Fakturace_2026", "Odstraněná pošta"];

        return `
            <div class="ol-ctx-popup" style="left:${cm.x}px; top:${cm.y}px;">
                <div class="ol-ctx-item" data-ol-ctx="copy"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.copy(14)}</span><span>Kopírovat</span></div></div>
                <div class="ol-ctx-item" data-ol-ctx="print"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.print(14)}</span><span>Rychlý tisk</span></div></div>
                <div class="ol-ctx-item" data-ol-ctx="reply"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.reply(14)}</span><span>Odpovědět</span></div></div>
                <div class="ol-ctx-item" data-ol-ctx="replyAll"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.replyAll(14)}</span><span>Odpovědět všem</span></div></div>
                <div class="ol-ctx-item" data-ol-ctx="forward"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.forward(14)}</span><span>Přeposlat</span></div></div>
                <div class="ol-ctx-sep"></div>
                <div class="ol-ctx-item" data-ol-ctx="toggle-read"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.mail(14, "#0078d4")}</span><span>${targetMail?.unread ? "Označit jako přečtené" : "Označit jako nepřečtené"}</span></div></div>

                <!-- Zařadit do kategorií > (114230.png) -->
                <div class="ol-ctx-item ${cm.subMenu === "categories" ? "is-open" : ""}" data-ol-sub="categories">
                    <div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.catGrid(14)}</span><span>Zařadit do kategorií</span></div><span>›</span>
                    <div class="ol-ctx-sub">
                        <div class="ol-ctx-item" data-ol-cat="clear"><span>Vymazat všechny kategorie</span></div>
                        <div class="ol-ctx-sep"></div>
                        ${this.categoriesList.map(c => `
                            <div class="ol-ctx-item" data-ol-cat="${c.name}|${c.color}|${c.bg}">
                                <div class="ol-ctx-item-left"><span class="ol-cat-box" style="background:${c.swatch};"></span><span>${c.name}</span></div>
                            </div>
                        `).join("")}
                        <div class="ol-ctx-sep"></div>
                        <div class="ol-ctx-item" data-ol-ctx="all-cats"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.catGrid(13)}</span><span>Všechny kategorie...</span></div></div>
                        <div class="ol-ctx-item" data-ol-ctx="quick-click"><span>Nastavit rychlé kliknutí...</span></div>
                    </div>
                </div>

                <!-- Zpracovat > (115047.png) -->
                <div class="ol-ctx-item ${cm.subMenu === "followup" ? "is-open" : ""}" data-ol-sub="followup">
                    <div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.flag(14, "#d13438")}</span><span>Zpracovat</span></div><span>›</span>
                    <div class="ol-ctx-sub">
                        <div class="ol-ctx-item" data-ol-follow="today"><div class="ol-ctx-item-left">${ic.flag(13, "#d13438")}<span>Dnes</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="tomorrow"><div class="ol-ctx-item-left">${ic.flag(13, "#d13438")}<span>Zítra</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="week"><div class="ol-ctx-item-left">${ic.flag(13, "#d13438")}<span>Tento týden</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="nextweek"><div class="ol-ctx-item-left">${ic.flag(13, "#d13438")}<span>Příští týden</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="nodate"><div class="ol-ctx-item-left">${ic.flag(13, "#d13438")}<span>Bez data</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="custom"><div class="ol-ctx-item-left">${ic.flag(13, "#605e5c")}<span>Vlastní...</span></div></div>
                        <div class="ol-ctx-sep"></div>
                        <div class="ol-ctx-item" data-ol-follow="reminder"><div class="ol-ctx-item-left">${ic.bell(13, "#323130")}<span>Přidat připomenutí...</span></div></div>
                        <div class="ol-ctx-sep"></div>
                        <div class="ol-ctx-item" data-ol-follow="done"><div class="ol-ctx-item-left">${ic.flagDone(13, "#107c10")}<span>Označit jako splněné</span></div></div>
                        <div class="ol-ctx-item" data-ol-follow="clear"><div class="ol-ctx-item-left">${ic.ignore(13, "#605e5c")}<span>Vymazat příznak</span></div></div>
                    </div>
                </div>

                <div class="ol-ctx-item" data-ol-ctx="policy"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.policy(14)}</span><span>Přiřadit zásadu</span></div><span>›</span></div>
                <div class="ol-ctx-item" data-ol-ctx="related"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.related(14)}</span><span>Najít související</span></div><span>›</span></div>
                <div class="ol-ctx-sep"></div>
                <div class="ol-ctx-item" data-ol-ctx="quicksteps"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.bolt(14)}</span><span>Rychlé kroky</span></div><span>›</span></div>

                <!-- Pravidla > (114547.png) -->
                <div class="ol-ctx-item ${cm.subMenu === "rules" ? "is-open" : ""}" data-ol-sub="rules">
                    <div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.rules(14)}</span><span>Pravidla</span></div><span>›</span>
                    <div class="ol-ctx-sub" style="width:280px;">
                        <div class="ol-ctx-item" data-ol-rule="always_move"><span style="overflow:hidden; text-overflow:ellipsis;">Vždy přesunout zprávy od: ${this.escapeHtml(targetMail?.sender || "")}</span></div>
                        <div class="ol-ctx-item" data-ol-rule="create_rule"><div class="ol-ctx-item-left">${ic.mail(13, "#0078d4")}<span>Vytvořit pravidlo...</span></div></div>
                        <div class="ol-ctx-item" data-ol-rule="manage_rules"><div class="ol-ctx-item-left">${ic.settings(13, "#323130")}<span>Spravovat pravidla a upozornění...</span></div></div>
                    </div>
                </div>

                <!-- Přesunout > -->
                <div class="ol-ctx-item ${cm.subMenu === "move" ? "is-open" : ""}" data-ol-sub="move">
                    <div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.folderMove(14)}</span><span>Přesunout</span></div><span>›</span>
                    <div class="ol-ctx-sub">
                        ${moveFolders.map(fn => `<div class="ol-ctx-item" data-ol-move="${this.escapeHtml(fn)}"><div class="ol-ctx-item-left">${ic.folder(13, "#0078d4")}<span>${this.escapeHtml(fn)}</span></div></div>`).join("")}
                    </div>
                </div>

                <div class="ol-ctx-item" data-ol-ctx="onenote"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.onenote(14)}</span><span>Poslat do OneNotu</span></div></div>
                <div class="ol-ctx-sep"></div>
                <div class="ol-ctx-item" data-ol-ctx="ignore"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.ignore(14, "#a4262c")}</span><span>Ignorovat</span></div></div>

                <!-- Nevyžádaná pošta > -->
                <div class="ol-ctx-item ${cm.subMenu === "junk" ? "is-open" : ""}" data-ol-sub="junk">
                    <div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.junk(14, "#a4262c")}</span><span>Nevyžádaná pošta</span></div><span>›</span>
                    <div class="ol-ctx-sub">
                        <div class="ol-ctx-item" data-ol-ctx="block-sender"><span>Blokovat odesílatele</span></div>
                        <div class="ol-ctx-item" data-ol-ctx="safe-sender"><span>Nikdy neblokovat odesílatele</span></div>
                    </div>
                </div>

                <div class="ol-ctx-item" data-ol-ctx="delete"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.trash(14)}</span><span>Odstranit</span></div></div>
                <div class="ol-ctx-item" data-ol-ctx="archive"><div class="ol-ctx-item-left"><span class="ol-ctx-icon">${ic.archive(14, "#107c10")}</span><span>Archivovat...</span></div></div>
            </div>
        `;
    },

    // ========================================================================
    // BACKSTAGE MENU "SOUBOR" (112905.png, 114724.png)
    // ========================================================================
    renderBackstage() {
        const s = this.state;
        const ic = this.icon;
        const isCompose = s.backstageContext === "compose";

        return `
            <div class="ol-backstage">
                <aside class="ol-bs-sidebar">
                    <button class="ol-bs-backbtn" id="ol-bs-back" title="Zpět">←</button>
                    <div class="ol-bs-navitem active">${ic.info(15, "#0078d4")} Informace</div>
                    ${isCompose ? `
                        <div class="ol-bs-navitem" id="ol-bs-save-as">${ic.save(15)} Uložit</div>
                        <div class="ol-bs-navitem" id="ol-bs-save-as2">${ic.editor(15)} Uložit jako</div>
                        <div class="ol-bs-navitem" id="ol-bs-print">${ic.print(15)} Tisk</div>
                        <div class="ol-bs-navitem" id="ol-bs-back2">${ic.folder(15)} Zavřít</div>
                    ` : `
                        <div class="ol-bs-navitem">${ic.folder(15)} Otevřít a exportovat</div>
                        <div class="ol-bs-navitem" id="ol-bs-save-as">${ic.save(15)} Uložit jako</div>
                        <div class="ol-bs-navitem">${ic.attach(15)} Uložit přílohy</div>
                        <div class="ol-bs-navitem" id="ol-bs-print">${ic.print(15)} Tisk</div>
                    `}
                    <div style="margin-top:auto; border-top:1px solid #d2d0ce; padding-top:6px;">
                        <div class="ol-bs-navitem">${ic.users(15)} Účet Office</div>
                        <div class="ol-bs-navitem" id="ol-bs-open-options">${ic.settings(15)} Možnosti</div>
                        <div class="ol-bs-navitem" id="ol-bs-exit">${ic.exit(15)} Konec</div>
                    </div>
                </aside>

                <main class="ol-bs-main">
                    ${isCompose ? `
                        <h2 style="font-size:19px; font-weight:600; margin-bottom:18px;">${this.escapeHtml(s.composeSubject || "Šablona")}</h2>
                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn">
                                ${ic.lock(24)}
                                <span>Šifrovat<br>▾</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Šifrovat tuto položku</div>
                                <div style="color:#605e5c; margin-top:4px;">Umožňuje nastavit omezení pro tuto položku. Příjemcům můžete například znemožnit přeposlání zprávy dalším lidem.</div>
                            </div>
                        </div>
                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn">
                                ${ic.folderMove(24)}
                                <span>Přesunout<br>do složky ▾</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Přesunout položku do jiné složky</div>
                                <div style="color:#605e5c; margin-top:4px;">Aktuální složka: Odchozí pošta</div>
                            </div>
                        </div>
                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn">
                                ${ic.rules(24)}
                                <span>Vlastnosti</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Vlastnosti</div>
                                <div style="color:#605e5c; margin-top:4px;">Nastavení a zobrazení upřesňujících možností této položky</div>
                            </div>
                        </div>
                    ` : `
                        <h2 style="font-size:19px; font-weight:600; margin-bottom:14px;">Informace o účtu</h2>
                        <div style="border:1px solid #8a8886; background:#ffffff; padding:6px 12px; width:440px; display:flex; align-items:center; gap:10px; margin-bottom:8px;">
                            <span style="background:#0078d4; color:white; font-weight:700; padding:4px 8px; border-radius:2px;">E</span>
                            <div>
                                <div style="font-weight:600;">jana.testovaci@firma-priklad.cz</div>
                                <div style="font-size:11px; color:#605e5c;">Microsoft Exchange</div>
                            </div>
                            <span style="margin-left:auto;">∨</span>
                        </div>
                        <button class="ol-form-btn" style="margin-bottom:22px;">+ Přidat účet</button>

                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn">
                                ${ic.settings(24, "#0078d4")}
                                <span>Nastavení<br>účtu ▾</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Nastavení účtu</div>
                                <div style="color:#605e5c; margin-top:4px;">Umožňuje změnit nastavení tohoto účtu.<br>• Webový přístup: <a href="#" style="color:#0078d4;">https://outlook.example.com/owa/firma-priklad.cz/</a></div>
                            </div>
                            <div class="ol-bs-avatar-card">
                                <div class="ol-bs-avatar-photo">JT</div>
                                <a href="#" style="font-size:11.5px; color:#0078d4;">Změnit</a>
                            </div>
                        </div>

                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn" id="ol-bs-copilot">
                                ${ic.copilot(26)}
                                <span>Nastavení nástroje<br>Copilot</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Nastavení nástroje Copilot</div>
                                <div style="color:#605e5c; margin-top:4px;">Copilot v aplikaci Outlook pomáhá pracovat efektivněji – shrnuje vlákna, vytváří návrhy e-mailů a poskytuje koučování.</div>
                            </div>
                        </div>

                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn" id="ol-bs-autoreply">
                                ${ic.doorOut(24)}
                                <span>Automatické<br>odpovědi</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Automatické odpovědi (Mimo kancelář)</div>
                                <div style="color:#605e5c; margin-top:4px;">Pomocí automatických odpovědí můžete ostatním oznamovat, že jste mimo kancelář nebo na dovolené.</div>
                            </div>
                        </div>

                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn">
                                ${ic.broom(24, "#323130")}
                                <span>Nástroje<br>▾</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Nastavení poštovní schránky</div>
                                <div style="color:#605e5c; margin-top:4px;">Spravujte velikost poštovní schránky vyprázdněním odstraněných položek a archivací.</div>
                                <div class="ol-quota-bar"><div class="ol-quota-fill"></div></div>
                                <div style="font-size:11px; color:#323130;">• 90,7 GB volného místa z 99 GB</div>
                            </div>
                        </div>

                        <div class="ol-bs-row">
                            <button class="ol-bs-squarebtn" id="ol-bs-rules">
                                ${ic.rules(24)}
                                <span>Spravovat pravidla<br>a upozornění</span>
                            </button>
                            <div>
                                <div style="font-size:14px; font-weight:600;">Pravidla a upozornění</div>
                                <div style="color:#605e5c; margin-top:4px;">Pravidla vám usnadní automatické uspořádávání příchozích e-mailových zpráv.</div>
                            </div>
                        </div>
                    `}
                </main>
            </div>
        `;
    },

    // ========================================================================
    // OKNO NOVÁ ZPRÁVA (114441.png)
    // ========================================================================
    renderComposeAppsMenu() {
        const ic = this.icon;
        return `
            <div class="ol-apps-menu" id="ol-apps-menu">
                <div class="ol-apps-menu-title">Všechny aplikace</div>
                <button class="ol-apps-item" id="ol-app-my-templates">${ic.templates(16)}<span>My Templates</span></button>
                <button class="ol-apps-item" disabled>${ic.clock(16, "#8a8886")}<span>Viva Insights</span></button>
                <button class="ol-apps-item" disabled>${ic.tasks(16, "#8a8886")}<span>Forms</span></button>
                <button class="ol-apps-item" disabled>${ic.editor(16, "#8a8886")}<span>Zkontrolovat pravopis</span></button>
            </div>
        `;
    },

    renderMyTemplatesPanel() {
        const templates = [
            { name: "Mám zpoždění", preview: "Dobrý den, omlouvám se, s odpovědí mám zpoždění. Ozvu se do konce dne." },
            { name: "Oběd?", preview: "Ahoj, nechceš jít na oběd? Dej vědět, kdy se ti hodí." },
            { name: "Odpovím později", preview: "Děkuji za zprávu. Na podrobnou odpověď se podívám později." }
        ];
        return `
            <aside class="ol-mytpl-panel" id="ol-mytpl-panel">
                <header class="ol-mytpl-head">
                    <span>My Templates</span>
                    <button class="ol-mytpl-close" id="ol-close-my-templates" title="Zavřít">✕</button>
                </header>
                <button class="ol-mytpl-new" id="ol-mt-new">+ Šablona</button>
                <div class="ol-mytpl-list">
                    ${templates.map((t, i) => `
                        <div class="ol-mytpl-item" data-ol-tpl-insert="${i}">
                            <div class="ol-mytpl-name">${t.name}</div>
                            <div class="ol-mytpl-preview">${t.preview}</div>
                        </div>
                    `).join("")}
                </div>
            </aside>
        `;
    },

    renderComposeRibbon() {
        const s = this.state;
        const ic = this.icon;
        if (s.composeTab === "message") {
            return `
                <div class="ol-ribbon">
                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.paste(22)}<span>Vložit<br>▾</span></button>
                            <div class="ol-rstack">
                                <button class="ol-rbtn-sm" title="Vyjmout">${ic.cut(13)}</button>
                                <button class="ol-rbtn-sm" title="Kopírovat">${ic.copy(13)}</button>
                                <button class="ol-rbtn-sm" title="Kopírovat formát">${ic.editor(13)}</button>
                            </div>
                        </div>
                        <div class="ol-rgroup-title">Schránka</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <div class="ol-fmt-bar">
                                <div class="ol-fmt-row">
                                    <select class="ol-fmt-select" style="width:74px;"><option>Arial</option><option>Calibri</option><option>Segoe UI</option></select>
                                    <select class="ol-fmt-select" style="width:42px;"><option>10</option><option>11</option><option>12</option></select>
                                    <button class="ol-fmt-btn" title="Zvětšit písmo">A<sup>+</sup></button>
                                    <button class="ol-fmt-btn" title="Zmenšit písmo">A<sup>-</sup></button>
                                </div>
                                <div class="ol-fmt-row">
                                    <button class="ol-fmt-btn" data-ol-fmt="bold"><b>B</b></button>
                                    <button class="ol-fmt-btn" data-ol-fmt="italic"><i>I</i></button>
                                    <button class="ol-fmt-btn" data-ol-fmt="underline"><u>U</u></button>
                                    <span class="ol-fmt-sep"></span>
                                    <button class="ol-fmt-btn" title="Barva zvýraznění"><span style="border-bottom:3px solid #ffe100;">ab</span></button>
                                    <button class="ol-fmt-btn" title="Barva písma"><span style="border-bottom:3px solid #d13438; font-weight:700;">A</span></button>
                                    <span class="ol-fmt-sep"></span>
                                    <button class="ol-fmt-btn" title="Odrážky">•≡</button>
                                    <button class="ol-fmt-btn" title="Číslování">1≡</button>
                                </div>
                            </div>
                        </div>
                        <div class="ol-rgroup-title">Základní text</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.book(20)}<span>Adresář</span></button>
                            <button class="ol-rbtn-lg">${ic.users(20)}<span>Kontrola<br>jmen</span></button>
                        </div>
                        <div class="ol-rgroup-title">Jména</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <div class="ol-rstack">
                                <button class="ol-rbtn-sm ${s.dropdown?.type === "attach" ? "active" : ""}" id="ol-btn-attach" data-ol-dd-trigger>${ic.attach(13)} Připojit soubor ▾</button>
                                <button class="ol-rbtn-sm" id="ol-btn-link">${ic.link(13)} Odkaz ▾</button>
                                <button class="ol-rbtn-sm ${s.dropdown?.type === "signature" ? "active" : ""}" id="ol-btn-signature" data-ol-dd-trigger>${ic.signature(13)} Podpis ▾</button>
                            </div>
                        </div>
                        <div class="ol-rgroup-title">Zahrnout</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg ${s.dropdown?.type === "loop" ? "active" : ""}" id="ol-btn-loop" data-ol-dd-trigger>${ic.loop(20)}<span>Součásti<br>Loop ▾</span></button>
                        </div>
                        <div class="ol-rgroup-title">Spolupracovat</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.policy(20)}<span>Přiřadit<br>zásadu ▾</span></button>
                            <div class="ol-rstack">
                                <button class="ol-rbtn-sm" title="Zpracovat">${ic.flag(13, "#d13438")}</button>
                                <button class="ol-rbtn-sm" title="Vysoká důležitost">${ic.alert(13, "#d13438")}</button>
                                <button class="ol-rbtn-sm" title="Nízká důležitost">${ic.lowPrio(13, "#0078d4")}</button>
                            </div>
                        </div>
                        <div class="ol-rgroup-title">Značky</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg ${s.dictating ? "is-dictating" : ""}" id="ol-btn-dictate">${ic.mic(20, s.dictating ? "#d13438" : "#0078d4")}<span>Diktovat</span></button>
                        </div>
                        <div class="ol-rgroup-title">Hlas</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg ${s.composeAppsOpen ? "active" : ""}" id="ol-btn-all-apps">${ic.apps(20)}<span>Všechny<br>aplikace</span></button>
                        </div>
                        <div class="ol-rgroup-title">Aplikace</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.shield(20)}<span>Citlivost<br>▾</span></button>
                        </div>
                        <div class="ol-rgroup-title">Citlivost</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.editor(20)}<span>Editor</span></button>
                        </div>
                        <div class="ol-rgroup-title">Editor</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.reader(20)}<span>Asistivní<br>čtečka</span></button>
                        </div>
                        <div class="ol-rgroup-title">Asistivní nástroje</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg">${ic.poll(20)}<span>Nový Plánovací<br>průzkum</span></button>
                        </div>
                        <div class="ol-rgroup-title">Najít čas</div>
                    </div>

                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            <button class="ol-rbtn-lg ${s.myTemplatesOpen ? "active" : ""}" id="ol-btn-view-templates">${ic.templates(20)}<span>View<br>Templates</span></button>
                        </div>
                        <div class="ol-rgroup-title">My Templates</div>
                    </div>
                </div>
            `;
        }

        const extraTabs = {
            insert: [
                { title: "Zahrnout", buttons: [{ label: "Připojit<br>soubor ▾", ico: ic.attach(20), id: "ol-btn-attach", trigger: true }, { label: "Podpis ▾", ico: ic.signature(20), id: "ol-btn-signature", trigger: true }, { label: "Kalendář", ico: ic.calendar(20) }] },
                { title: "Odkazy", buttons: [{ label: "Odkaz ▾", ico: ic.link(20) }] },
                { title: "Spolupráce", buttons: [{ label: "Součásti<br>Loop ▾", ico: ic.loop(20), id: "ol-btn-loop", trigger: true }] }
            ],
            options: [
                { title: "Zobrazit pole", buttons: [{ label: "Skrytá", ico: ic.users(20) }, { label: "Od", ico: ic.mail(20) }] },
                { title: "Šifrovat", buttons: [{ label: "Šifrovat ▾", ico: ic.lock(20) }] },
                { title: "Sledování", buttons: [{ label: "Oznámení<br>o přečtení", ico: ic.check(20) }] }
            ],
            format: [
                { title: "Formát", buttons: [{ label: "HTML", ico: ic.file(20) }, { label: "Prostý text", ico: ic.file(20, "#605e5c") }] },
                { title: "Lupa", buttons: [{ label: "Lupa", ico: ic.zoom(20) }] }
            ],
            review: [
                { title: "Kontrola", buttons: [{ label: "Pravopis<br>a gramatika", ico: ic.check(20) }, { label: "Editor", ico: ic.editor(20) }] },
                { title: "Jazyk", buttons: [{ label: "Přeložit ▾", ico: ic.translate(20) }] }
            ]
        };
        const groups = extraTabs[s.composeTab] || [];
        return `
            <div class="ol-ribbon">
                ${groups.map(g => `
                    <div class="ol-rgroup">
                        <div class="ol-rgroup-content">
                            ${g.buttons.map(b => `
                                <button class="ol-rbtn-lg" ${b.id ? `id="${b.id}"` : ""} ${b.trigger ? "data-ol-dd-trigger" : ""}>
                                    <span class="ol-rbtn-ico">${b.ico}</span>
                                    <span>${b.label}</span>
                                </button>
                            `).join("")}
                        </div>
                        <div class="ol-rgroup-title">${g.title}</div>
                    </div>
                `).join("")}
            </div>
        `;
    },

    renderComposeWindow() {
        const s = this.state;
        const ic = this.icon;
        return `
            <div class="ol-modal-layer">
                <div class="ol-win-frame">
                    <header class="ol-titlebar">
                        <div class="ol-titlebar-left">
                            ${ic.mail(15, "#fff")}
                            <button class="ol-qaccess-icon" title="Uložit">${ic.save(13, "#fff")}</button>
                            <button class="ol-qaccess-icon" title="Zpět">${ic.undo(13, "#fff")}</button>
                            <span class="ol-titlebar-title">${this.escapeHtml(s.composeSubject || "Bez názvu")} - Zpráva (HTML)</span>
                        </div>
                        <div class="ol-win-controls"><button class="ol-win-btn close" id="ol-close-compose">✕</button></div>
                    </header>

                    <nav class="ol-menubar">
                        <div class="ol-menubar-left">
                            <div class="ol-menu-item file-btn" id="ol-btn-file-compose">Soubor</div>
                            ${[["message", "Zpráva"], ["insert", "Vložení"], ["options", "Možnosti"], ["format", "Formátování textu"], ["review", "Revize"]].map(([key, label]) => `
                                <div class="ol-menu-item ${s.composeTab === key ? "active" : ""}" data-ol-ctab="${key}">${label}</div>
                            `).join("")}
                            <div class="ol-menu-item">Nápověda</div>
                            <span class="ol-tellme-inline">${ic.bulb(14, "#605e5c")} Řekněte mi, co chcete udělat</span>
                        </div>
                        <div class="ol-menubar-right"><span class="ol-copilot-pill">${ic.copilot(14)} Copilot ▾</span></div>
                    </nav>

                    ${this.renderComposeRibbon()}

                    ${s.dictating ? `
                        <div class="ol-dictate-bar">
                            <span class="ol-dictate-dot"></span>
                            <span><strong>Diktování aktivní</strong> – poslouchám (Čeština)... Text byl vložen do zprávy.</span>
                            <button class="ol-form-btn" id="ol-stop-dictate" style="margin-left:auto;">Zastavit diktování</button>
                        </div>
                    ` : ""}

                    <div style="padding:10px 18px; display:flex; gap:14px; border-bottom:1px solid #d2d0ce;">
                        <button class="ol-send-tall" id="ol-send-compose">
                            ${ic.send(20, "#323130")}
                            <span>Poslat</span>
                        </button>
                        <div style="flex:1;">
                            <div class="ol-field-line"><button class="ol-pill-btn" style="min-width:74px;">Komu</button><input type="text" id="ol-compose-to" value="${this.escapeHtml(s.composeTo)}" style="border:none; outline:none; flex:1;" placeholder="Zadejte příjemce..."></div>
                            <div class="ol-field-line"><button class="ol-pill-btn" style="min-width:74px;">Kopie</button><input type="text" id="ol-compose-cc" value="${this.escapeHtml(s.composeCc)}" style="border:none; outline:none; flex:1;"></div>
                            <div class="ol-field-line" style="border-bottom:none;">
                                <span style="width:74px; color:#605e5c; padding-left:6px;">Předmět</span>
                                <input type="text" id="ol-compose-subject" style="border:none; outline:none; flex:1; font-weight:600;" value="${this.escapeHtml(s.composeSubject)}">
                                <span style="font-size:11px; color:#323130; display:inline-flex; align-items:center; gap:4px;">${ic.shield(13, "#ca5010")} Skupina\\Skupina-Viditelna ∨</span>
                            </div>
                        </div>
                    </div>

                    ${s.attachments.length ? `
                        <div class="ol-attach-strip">
                            ${s.attachments.map((name, idx) => `
                                <span class="ol-attach-chip">${ic.attach(12)} ${this.escapeHtml(name)} <button class="ol-attach-rm" data-ol-rm-att="${idx}" title="Odebrat přílohu">✕</button></span>
                            `).join("")}
                        </div>
                    ` : ""}

                    <textarea id="ol-compose-body" style="flex:1; border:none; outline:none; padding:16px 20px; font-family:Arial, sans-serif; font-size:13px; resize:none;" placeholder="Napište text zprávy nebo klikněte vlevo nahoře na Soubor → Uložit jako pro uložení šablony (*.oft)...">${this.escapeHtml(s.composeBody)}</textarea>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // DIALOG "ULOŽIT JAKO" PRO ŠABLONU *.OFT (114753.png)
    // ========================================================================
    renderSaveAsDialog() {
        const s = this.state;
        const ic = this.icon;
        const fakeFolders = ["Archiv_2025", "Copilot_Prompty", "Denní_kontrola", "Tabulky_Excel", "Knihy", "Moje_soubory", "Poznámky"];

        return `
            <div class="ol-modal-layer ol-saveas-layer">
                <div class="ol-dialog-frame" style="width:680px;">
                    <div class="ol-dialog-top">
                        <span style="display:inline-flex;align-items:center;gap:6px;">${ic.save(14)} Uložit jako</span>
                        <span style="cursor:pointer;" id="ol-close-saveas">✕</span>
                    </div>
                    <div style="padding:8px 12px; border-bottom:1px solid #edebe9; display:flex; gap:8px; align-items:center;">
                        <span>← → ↑</span>
                        <div style="flex:1; border:1px solid #d2d0ce; padding:3px 8px; background:#fff; display:flex; align-items:center; gap:6px;">${ic.folder(13, "#ca5010")} Jana – Ukázková firma ▸ Dokumenty</div>
                        <input type="text" placeholder="Prohledat: Dokumenty" style="width:160px; padding:3px 6px; border:1px solid #d2d0ce;">
                    </div>

                    <div style="display:flex; height:240px; border-bottom:1px solid #d2d0ce;">
                        <div style="width:165px; border-right:1px solid #edebe9; padding:8px; color:#323130; font-size:11.5px;">
                            <div style="padding:4px;">Domů</div>
                            <div style="padding:4px;">Galerie</div>
                            <div style="padding:4px; background:#e1dfdd; font-weight:600; display:flex; align-items:center; gap:5px;">${ic.cloud(13)} OneDrive</div>
                            <div style="padding:4px; margin-top:6px;">Stažené soubory</div>
                            <div style="padding:4px;">Dokumenty</div>
                        </div>
                        <div style="flex:1; padding:8px 12px; overflow-y:auto;">
                            <table style="width:100%; border-collapse:collapse; font-size:11.5px;">
                                <thead>
                                    <tr style="color:#605e5c; border-bottom:1px solid #edebe9; text-align:left;">
                                        <th style="padding:4px;">Název</th><th>Stav</th><th>Datum změny</th><th>Typ</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    ${fakeFolders.map(fn => `
                                        <tr>
                                            <td style="padding:4px;"><span style="display:inline-flex;align-items:center;gap:6px;">${ic.folder(13, "#ca5010")} ${fn}</span></td>
                                            <td>${ic.cloud(13)}</td>
                                            <td style="color:#605e5c;">19.10.2026 9:45</td>
                                            <td style="color:#605e5c;">Složka souborů</td>
                                        </tr>
                                    `).join("")}
                                </tbody>
                            </table>
                        </div>
                    </div>

                    <div style="padding:12px 16px; background:#f8f8f8;">
                        <div style="display:flex; align-items:center; margin-bottom:8px;">
                            <label style="width:110px; text-align:right; padding-right:10px;">Název souboru:</label>
                            <input type="text" id="ol-saveas-name" style="flex:1; padding:4px 6px; border:1px solid #8a8886;" value="${this.escapeHtml(s.saveAsFileName)}">
                        </div>
                        <div style="display:flex; align-items:center; margin-bottom:12px;">
                            <label style="width:110px; text-align:right; padding-right:10px;">Uložit jako typ:</label>
                            <select id="ol-saveas-type" style="flex:1; padding:4px 6px; border:1.5px solid #0078d4; font-weight:600;">
                                <option value="msg" ${s.saveAsFileType === "msg" ? "selected" : ""}>Formát zpráv aplikace Outlook - Unicode (*.msg)</option>
                                <option value="oft" ${s.saveAsFileType === "oft" ? "selected" : ""}>Šablona Outlook (*.oft)</option>
                                <option value="txt" ${s.saveAsFileType === "txt" ? "selected" : ""}>Pouze text (*.txt)</option>
                                <option value="htm" ${s.saveAsFileType === "htm" ? "selected" : ""}>HTML (*.htm;*.html)</option>
                            </select>
                        </div>
                        <div style="display:flex; justify-content:flex-end; gap:8px;">
                            <button class="ol-pill-btn primary" id="ol-confirm-saveas" style="min-width:85px;">Uložit</button>
                            <button class="ol-pill-btn" id="ol-close-saveas2" style="min-width:85px;">Zrušit</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // OKNO NOVÁ SCHŮZKA + MÍSTNOSTI + POMOCNÍK PRO PLÁNOVÁNÍ (112458–112749)
    // ========================================================================
    renderMeetingWindow() {
        const s = this.state;
        const ic = this.icon;
        const allRooms = [
            { id: "Zasedacka_Praha_1NP_A_Alpy_A117", cap: 6, floor: "1NP", feat: "tv", loc: "CZ Praha" },
            { id: "Zasedacka_Praha_1NP_A_Balt_A109", cap: 8, floor: "1NP", feat: "teams", loc: "CZ Praha" },
            { id: "Zasedacka_Praha_1NP_A_Tatry_A121 (Teams)", cap: 30, floor: "1NP", feat: "teams", loc: "CZ Praha" },
            { id: "Zasedacka_Praha_2NP_A_Dunaj_A218", cap: 12, floor: "2NP", feat: "tv", loc: "CZ Praha" },
            { id: "Zasedacka_Praha_2NP_Silentbox_Sever", cap: 2, floor: "2NP", feat: "audio", loc: "CZ Praha" },
            { id: "Zasedacka_Praha_1NP_Silentbox_Jih", cap: 2, floor: "1NP", feat: "audio", loc: "CZ Praha" }
        ];
        const rooms = allRooms.filter(r => {
            if (s.roomFilterCap !== "all" && r.cap < Number(s.roomFilterCap)) return false;
            if (s.roomFilterFloor !== "all" && r.floor !== s.roomFilterFloor) return false;
            if (s.roomFilterFeat !== "all" && r.feat !== s.roomFilterFeat) return false;
            return true;
        });

        return `
            <div class="ol-modal-layer">
                <div class="ol-win-frame">
                    <header class="ol-titlebar">
                        <div class="ol-titlebar-left">
                            ${ic.calendar(15, "#fff")}
                            <button class="ol-qaccess-icon">${ic.save(13, "#fff")}</button>
                            <button class="ol-qaccess-icon">${ic.undo(13, "#fff")}</button>
                            <span class="ol-titlebar-title">${this.escapeHtml(s.meetingTitle || "Bez názvu")} - Schůzka</span>
                        </div>
                        <div class="ol-win-controls"><button class="ol-win-btn close" id="ol-close-meeting">✕</button></div>
                    </header>

                    <nav class="ol-menubar">
                        <div class="ol-menubar-left">
                            <div class="ol-menu-item file-btn">Soubor</div>
                            <div class="ol-menu-item ${s.meetingTab === "appointment" ? "active" : ""}" data-ol-mtab="appointment">Schůzka</div>
                            <div class="ol-menu-item ${s.meetingTab === "scheduling" ? "active" : ""}" data-ol-mtab="scheduling">Pomocník pro plánování</div>
                            <div class="ol-menu-item">Vložení</div>
                            <div class="ol-menu-item">Formátování textu</div>
                            <span class="ol-tellme-inline">${ic.bulb(14)} Řekněte mi, co chcete udělat</span>
                        </div>
                        <div class="ol-menubar-right"><span class="ol-copilot-pill">${ic.copilot(14)} Copilot ▾</span></div>
                    </nav>

                    <div class="ol-ribbon">
                        ${s.meetingTab === "appointment" ? `
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <button class="ol-rbtn-lg" id="ol-meeting-del">${ic.trash(20)}<span>Odstranit</span></button>
                                </div>
                                <div class="ol-rgroup-title">Akce</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <button class="ol-rbtn-lg ${s.meetingTeamsEnabled ? "active" : ""}" id="ol-meeting-toggle-teams">${ic.teams(22)}<span>${s.meetingTeamsEnabled ? "Nehostovat<br>online" : "Schůzka v<br>Teams"}</span></button>
                                    <button class="ol-rbtn-lg">${ic.settings(20)}<span>Možnosti<br>schůzky</span></button>
                                </div>
                                <div class="ol-rgroup-title">Schůzka Teams</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <button class="ol-rbtn-lg">${ic.onenote(20)}<span>Poslat do<br>OneNotu</span></button>
                                </div>
                                <div class="ol-rgroup-title">OneNote</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <div class="ol-rstack">
                                        <button class="ol-rbtn-sm">${ic.book(13)} Adresář</button>
                                        <button class="ol-rbtn-sm">${ic.users(13)} Kontrola jmen</button>
                                        <button class="ol-rbtn-sm">${ic.mail(13)} Možnosti odpovědi ▾</button>
                                    </div>
                                </div>
                                <div class="ol-rgroup-title">Účastníci</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <div class="ol-rstack">
                                        <div style="font-size:11px;">Zobrazit jako: <select style="font-size:11px;"><option>Nemám čas</option><option>Volno</option><option>Nezávazně</option></select></div>
                                        <div style="font-size:11px; margin-top:3px;">Připomenutí: <select style="font-size:11px;"><option>15 min.</option><option>30 min.</option></select></div>
                                    </div>
                                    <button class="ol-rbtn-lg">${ic.repeat(20)}<span>Opakování</span></button>
                                </div>
                                <div class="ol-rgroup-title">Možnosti</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <button class="ol-rbtn-lg" id="ol-switch-to-sched">${ic.calendar(20, "#0078d4")}<span>Pomocník pro<br>plánování</span></button>
                                    <button class="ol-rbtn-lg">${ic.poll(20)}<span>Nový Plánovací<br>průzkum</span></button>
                                </div>
                                <div class="ol-rgroup-title">Najít čas</div>
                            </div>
                        ` : `
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content" style="position:relative;">
                                    <button class="ol-rbtn-lg">${ic.sync(20, "#107c10")}<span>Aktualizovat<br>dostupnost</span></button>
                                    <button class="ol-rbtn-lg ${s.autoPickMenuOpen ? "active" : ""}" id="ol-btn-autopick">${ic.search(20, "#0078d4")}<span>Automatický<br>termín ▾</span></button>
                                    ${s.autoPickMenuOpen ? `
                                        <div class="ol-ctx-popup" style="position:absolute; left:58px; top:64px; width:222px; z-index:2500;">
                                            <div class="ol-ctx-item" data-ol-autopick="11:35"><span>Povinné osoby</span></div>
                                            <div class="ol-ctx-item" data-ol-autopick="11:35"><span>Povinné osoby a jeden zdroj</span></div>
                                            <div class="ol-ctx-item" data-ol-autopick="11:35"><span>✓ Všechny osoby a jeden zdroj</span></div>
                                            <div class="ol-ctx-item" data-ol-autopick="11:35"><span>Všechny osoby a zdroje</span></div>
                                            <div class="ol-ctx-sep"></div>
                                            <div class="ol-ctx-item" data-ol-autopick="11:35"><span>Dřívější čas</span></div>
                                        </div>
                                    ` : ""}
                                </div>
                                <div class="ol-rgroup-title">Plánování</div>
                            </div>
                            <div class="ol-rgroup">
                                <div class="ol-rgroup-content">
                                    <button class="ol-rbtn-lg">${ic.users(20)}<span>Přidat<br>účastníky</span></button>
                                    <button class="ol-rbtn-lg">${ic.room(20)}<span>Přidat<br>místnosti</span></button>
                                    <button class="ol-rbtn-lg" id="ol-sched-open-rooms">${ic.search(20)}<span>Vyhledávač<br>místností</span></button>
                                </div>
                                <div class="ol-rgroup-title">Účastníci</div>
                            </div>
                        `}
                    </div>

                    <div style="display:flex; flex:1; overflow:hidden;">
                        <div style="flex:1; padding:12px 18px; overflow-y:auto; display:flex; flex-direction:column;">
                            <div style="font-size:11.5px; color:#323130; margin-bottom:8px; display:flex; align-items:center; gap:6px;">${ic.info(14)} Toto pozvání na schůzku jste ještě neodeslali.</div>

                            <div style="display:flex; gap:14px; align-items:flex-start; border-bottom:1px solid #d2d0ce; padding-bottom:12px;">
                                <button class="ol-send-tall" id="ol-send-meeting">
                                    ${ic.send(20, "#323130")}
                                    <span>Poslat</span>
                                </button>

                                <div style="flex:1;">
                                    ${s.meetingTab === "appointment" ? `
                                        <div class="ol-field-line" style="border-bottom-color:#0078d4;">
                                            <span style="width:118px; text-align:center; color:#605e5c;">Název</span>
                                            <input type="text" id="ol-meeting-title" value="${this.escapeHtml(s.meetingTitle)}" style="border:none; outline:none; flex:1;" placeholder="Zadejte název schůzky...">
                                        </div>
                                        <div class="ol-field-line">
                                            <button class="ol-pill-btn">Povinní účastníci</button>
                                            <input type="text" id="ol-meeting-req" style="border:none; outline:none; flex:1;" value="${this.escapeHtml(s.meetingReq)}">
                                        </div>
                                        <div class="ol-field-line">
                                            <button class="ol-pill-btn">Nepovinní účastníci</button>
                                            <input type="text" id="ol-meeting-opt" style="border:none; outline:none; flex:1;" value="${this.escapeHtml(s.meetingOpt)}">
                                        </div>
                                    ` : ""}

                                    <div class="ol-field-line" style="border-bottom:none; padding:6px 0;">
                                        <span style="width:118px; text-align:center; color:#605e5c;">Čas zahájení</span>
                                        <input type="text" value="po 19.10.2026" style="width:115px; padding:3px 6px; border:1px solid #8a8886;">
                                        <select id="ol-meeting-start-time" style="padding:3px 6px; border:1px solid #8a8886;">
                                            <option value="" ${!s.selectedTimeSlot ? "selected" : ""}>— vyberte —</option>
                                            <option value="11:35" ${s.selectedTimeSlot === "11:35" ? "selected" : ""}>11:35</option>
                                            <option value="13:00" ${s.selectedTimeSlot === "13:00" ? "selected" : ""}>13:00</option>
                                        </select>
                                        <label style="margin-left:8px;"><input type="checkbox"> Celý den</label>
                                        <label style="margin-left:8px;"><input type="checkbox"> Časová pásma</label>
                                    </div>
                                    <div class="ol-field-line" style="border-bottom:none; padding:2px 0 6px;">
                                        <span style="width:118px; text-align:center; color:#605e5c;">Čas ukončení</span>
                                        <input type="text" value="po 19.10.2026" style="width:115px; padding:3px 6px; border:1px solid #8a8886;">
                                        <select style="padding:3px 6px; border:1px solid #8a8886;">
                                            <option>12:00</option>
                                            <option>13:30</option>
                                        </select>
                                        <span style="color:#0078d4; margin-left:8px; cursor:pointer;">Nastavit jako opakované</span>
                                    </div>

                                    ${s.meetingTab === "appointment" ? `
                                        <div class="ol-field-line">
                                            <button class="ol-pill-btn">Místo</button>
                                            <input type="text" readonly style="border:none; outline:none; flex:1; text-decoration:underline;" value="${this.escapeHtml(s.selectedRoom || (s.meetingTeamsEnabled ? "Schůzka Microsoft Teams" : ""))}">
                                            <button class="ol-pill-btn" id="ol-toggle-rooms-btn" style="min-width:96px; display:inline-flex; align-items:center; justify-content:center; gap:5px;">${ic.room(13)} Místnosti</button>
                                        </div>
                                    ` : ""}
                                </div>
                            </div>

                            ${s.meetingTab === "appointment" ? `
                                <textarea id="ol-meeting-body" style="flex:1; margin-top:12px; border:none; outline:none; font-family:inherit; font-size:12.5px; line-height:1.55; resize:none;">${this.escapeHtml(s.meetingBody)}</textarea>
                            ` : `
                                <div style="margin-top:10px; flex:1; display:flex; flex-direction:column;">
                                    <table class="ol-sched-grid">
                                        <thead>
                                            <tr style="background:#faf9f8;">
                                                <th style="width:210px;">Všichni účastníci</th>
                                                <th>9:00</th>
                                                <th>10:00</th>
                                                <th>11:00</th>
                                                <th style="color:#0078d4;">11:35 – 12:00 (Volno)</th>
                                                <th>13:00</th>
                                                <th>14:00</th>
                                            </tr>
                                        </thead>
                                        <tbody>
                                            <tr>
                                                <td><strong>∨ Povinný účastník</strong></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-slot-free ${s.selectedTimeSlot === "11:35" ? "selected" : ""}" data-ol-pickslot="11:35">${s.selectedTimeSlot === "11:35" ? "✓ Vybráno" : "Volno"}</td>
                                                <td class="ol-sched-bar-busy"></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                            </tr>
                                            <tr>
                                                <td>☑ <u>Jana Testovací</u></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-bar-tentative"></td>
                                                <td class="ol-sched-slot-free ${s.selectedTimeSlot === "11:35" ? "selected" : ""}" data-ol-pickslot="11:35">Vybrat 11:35</td>
                                                <td class="ol-sched-bar-busy">Porada</td>
                                                <td class="ol-sched-bar-tentative"></td>
                                            </tr>
                                            <tr>
                                                <td>☑ <u>Eva Vzorová</u></td>
                                                <td></td>
                                                <td class="ol-sched-bar-busy">Nemá čas</td>
                                                <td></td>
                                                <td class="ol-sched-slot-free ${s.selectedTimeSlot === "11:35" ? "selected" : ""}" data-ol-pickslot="11:35">K dispozici</td>
                                                <td class="ol-sched-bar-busy">Nemá čas</td>
                                                <td></td>
                                            </tr>
                                            <tr>
                                                <td><strong>∨ Zdroj (místnost)</strong></td>
                                                <td></td><td></td><td></td>
                                                <td class="ol-sched-slot-free ${s.selectedTimeSlot === "11:35" ? "selected" : ""}" data-ol-pickslot="11:35">${s.selectedRoom ? "✓ Volná" : "Vyberte vpravo"}</td>
                                                <td></td><td></td>
                                            </tr>
                                        </tbody>
                                    </table>
                                    <div style="margin-top:auto; padding-top:8px; font-size:11px; color:#605e5c; display:flex; gap:14px;">
                                        <span><span style="display:inline-block;width:10px;height:10px;background:#4b53bc;margin-right:4px;"></span>Nemám čas</span>
                                        <span><span style="display:inline-block;width:10px;height:10px;background:#d2d0ce;margin-right:4px;"></span>Nezávazně</span>
                                        <span><span style="display:inline-block;width:10px;height:10px;background:#8764b8;margin-right:4px;"></span>Mimo kancelář</span>
                                    </div>
                                </div>
                            `}
                        </div>

                        ${s.meetingTab === "appointment" && s.roomsPanelOpen ? `
                            <aside class="ol-rooms-panel">
                                <div style="display:flex; justify-content:space-between; align-items:center; font-size:14px; font-weight:600; margin-bottom:10px;">
                                    <span>Místnosti</span>
                                    <button id="ol-close-rooms-panel" style="border:none;background:transparent;cursor:pointer;color:#605e5c;">✕</button>
                                </div>
                                <div style="display:flex; justify-content:space-between; font-size:11px; color:#323130; margin-bottom:3px;">
                                    <span>Budova</span><span id="ol-clear-room-filters" style="color:#0078d4; cursor:pointer;">Vymazat filtry</span>
                                </div>
                                <select id="ol-room-building" style="width:100%; padding:4px; border:1px solid #d2d0ce; margin-bottom:8px;">
                                    <option value="Seznam_mistnosti_Praha">Seznam_mistnosti_Praha</option>
                                </select>
                                <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px; margin-bottom:8px;">
                                    <div>
                                        <div style="font-size:10.5px; color:#605e5c;">Kapacita</div>
                                        <select id="ol-room-cap" style="width:100%; padding:3px; border:1px solid #d2d0ce; font-size:11px;">
                                            <option value="all" ${s.roomFilterCap === "all" ? "selected" : ""}>Libovolná</option>
                                            <option value="6" ${s.roomFilterCap === "6" ? "selected" : ""}>6+</option>
                                            <option value="12" ${s.roomFilterCap === "12" ? "selected" : ""}>12+</option>
                                        </select>
                                    </div>
                                    <div>
                                        <div style="font-size:10.5px; color:#605e5c;">Podlaží</div>
                                        <select id="ol-room-floor" style="width:100%; padding:3px; border:1px solid #d2d0ce; font-size:11px;">
                                            <option value="all" ${s.roomFilterFloor === "all" ? "selected" : ""}>Libovolné</option>
                                            <option value="1NP" ${s.roomFilterFloor === "1NP" ? "selected" : ""}>1NP</option>
                                            <option value="2NP" ${s.roomFilterFloor === "2NP" ? "selected" : ""}>2NP</option>
                                        </select>
                                    </div>
                                </div>
                                <div style="margin-bottom:10px;">
                                    <div style="font-size:10.5px; color:#605e5c;">Funkce</div>
                                    <select id="ol-room-feat" style="width:100%; padding:3px; border:1px solid #d2d0ce; font-size:11px;">
                                        <option value="all" ${s.roomFilterFeat === "all" ? "selected" : ""}>Výběr funkcí</option>
                                        <option value="teams" ${s.roomFilterFeat === "teams" ? "selected" : ""}>Microsoft Teams</option>
                                        <option value="tv" ${s.roomFilterFeat === "tv" ? "selected" : ""}>Obrazovka</option>
                                        <option value="audio" ${s.roomFilterFeat === "audio" ? "selected" : ""}>Audio / Silentbox</option>
                                    </select>
                                </div>
                                <div style="font-weight:600; margin-bottom:8px; font-size:11px;">Konferenční místnosti (${rooms.length})</div>
                                ${rooms.map(r => `
                                    <div class="ol-room-item ${s.selectedRoom === r.id ? "selected" : ""}" data-ol-room="${this.escapeHtml(r.id)}">
                                        <div class="ol-room-circle">${ic.room(14, "#fff")}</div>
                                        <div style="font-size:11px; line-height:1.35; min-width:0;">
                                            <div style="color:#201f1e; font-weight:600; word-break:break-word;">${this.escapeHtml(r.id)}</div>
                                            <div style="color:#107c10;">K dispozici <span style="color:#605e5c;">• ${r.cap} os. • ${r.floor} • ${r.loc}</span></div>
                                        </div>
                                    </div>
                                `).join("")}
                            </aside>
                        ` : ""}
                    </div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // OKNO ÚKOLU Z E-MAILU (115230.png)
    // ========================================================================
    renderTaskWindow() {
        const s = this.state;
        const ic = this.icon;
        return `
            <div class="ol-modal-layer">
                <div class="ol-win-frame" style="height:88%; width:92%;">
                    <header class="ol-titlebar">
                        <div class="ol-titlebar-left">
                            ${ic.tasks(15, "#fff")}
                            <button class="ol-qaccess-icon">${ic.save(13, "#fff")}</button>
                            <button class="ol-qaccess-icon">${ic.undo(13, "#fff")}</button>
                            <span class="ol-titlebar-title">${this.escapeHtml(s.taskSubject || "Úkol")} - Úkol</span>
                        </div>
                        <div class="ol-win-controls"><button class="ol-win-btn close" id="ol-close-task">✕</button></div>
                    </header>

                    <nav class="ol-menubar">
                        <div class="ol-menubar-left">
                            <div class="ol-menu-item file-btn">Soubor</div>
                            <div class="ol-menu-item active">Úkol</div>
                            <div class="ol-menu-item">Vložení</div>
                            <div class="ol-menu-item">Formátování textu</div>
                            <div class="ol-menu-item">Revize</div>
                            <span class="ol-tellme-inline">${ic.bulb(14)} Řekněte mi, co chcete udělat</span>
                        </div>
                    </nav>

                    <div class="ol-ribbon">
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg" id="ol-save-task">${ic.save(20, "#0078d4")}<span>Uložit<br>a zavřít</span></button>
                                <button class="ol-rbtn-lg" id="ol-del-task">${ic.trash(20)}<span>Odstranit</span></button>
                                <button class="ol-rbtn-lg">${ic.forward(20)}<span>Přeposlat</span></button>
                                <button class="ol-rbtn-lg">${ic.onenote(20)}<span>Poslat do<br>OneNotu</span></button>
                            </div>
                            <div class="ol-rgroup-title">Akce</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg active">${ic.tasks(20)}<span>Úkol</span></button>
                                <button class="ol-rbtn-lg">${ic.rules(20)}<span>Podrobnosti</span></button>
                            </div>
                            <div class="ol-rgroup-title">Zobrazit</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg" id="ol-save-task2">${ic.flagDone(20, "#107c10")}<span>Označit jako<br>dokončené</span></button>
                                <button class="ol-rbtn-lg">${ic.users(20)}<span>Přiřadit<br>úkol</span></button>
                            </div>
                            <div class="ol-rgroup-title">Spravovat úkol</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg">${ic.repeat(20)}<span>Opakování</span></button>
                            </div>
                            <div class="ol-rgroup-title">Opakování</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg">${ic.catGrid(20)}<span>Zařadit do<br>kategorií ▾</span></button>
                                <button class="ol-rbtn-lg">${ic.flag(20, "#d13438")}<span>Zpracovat<br>▾</span></button>
                            </div>
                            <div class="ol-rgroup-title">Značky</div>
                        </div>
                        <div class="ol-rgroup">
                            <div class="ol-rgroup-content">
                                <button class="ol-rbtn-lg">${ic.reader(20)}<span>Asistivní<br>čtečka</span></button>
                                <button class="ol-rbtn-lg">${ic.zoom(20)}<span>Lupa</span></button>
                            </div>
                            <div class="ol-rgroup-title">Asistivní nástroje</div>
                        </div>
                    </div>

                    <div style="padding:14px 22px; border-bottom:1px solid #d2d0ce;">
                        <div class="ol-field-line" style="border-bottom-color:#0078d4;">
                            <span style="width:95px; color:#605e5c;">Předmět</span>
                            <input type="text" id="ol-task-subject" style="border:none; outline:none; flex:1; font-size:14px;" value="${this.escapeHtml(s.taskSubject)}">
                        </div>
                        <div style="display:grid; grid-template-columns: 245px 235px 1fr; gap:8px 16px; margin-top:10px; font-size:11.5px; align-items:center;">
                            <div>Datum zahájení: <input type="text" value="Nikdy" style="width:110px; padding:2px 5px; border:1px solid #8a8886;"></div>
                            <div>Stav: <select id="ol-task-status" style="width:120px; padding:2px;"><option ${s.taskStatus === "Nezahájeno" ? "selected" : ""}>Nezahájeno</option><option ${s.taskStatus === "Probíhá" ? "selected" : ""}>Probíhá</option><option ${s.taskStatus === "Dokončeno" ? "selected" : ""}>Dokončeno</option></select></div>
                            <div></div>
                            <div>Termín splnění: &nbsp;<input type="text" value="Zítra" style="width:110px; padding:2px 5px; border:1px solid #8a8886;"></div>
                            <div>Priorita: <select id="ol-task-prio" style="width:120px; padding:2px;"><option ${s.taskPriority === "Střední" ? "selected" : ""}>Střední</option><option ${s.taskPriority === "Vysoká" ? "selected" : ""}>Vysoká</option><option ${s.taskPriority === "Nízká" ? "selected" : ""}>Nízká</option></select></div>
                            <div>Hotovo (%): <input type="text" id="ol-task-pct" value="${this.escapeHtml(s.taskPct)}" style="width:52px; padding:2px 4px; border:1px solid #8a8886;"></div>
                            <label style="display:inline-flex;align-items:center;gap:6px;"><input type="checkbox" id="ol-task-rem-chk" ${s.taskReminderEnabled ? "checked" : ""}> Připomenutí</label>
                            <div>Čas připomenutí: <select id="ol-task-rem-time" style="width:98px; padding:2px;" ${s.taskReminderEnabled ? "" : "disabled"}><option>Nikdy</option><option>09:00</option><option>14:00</option></select></div>
                            <div>Vlastník: <strong>${this.escapeHtml(s.taskOwner)}</strong></div>
                        </div>
                    </div>

                    <textarea id="ol-task-body" style="flex:1; border:none; outline:none; padding:16px 22px; font-family:inherit; font-size:12px; line-height:1.5; resize:none;">${this.escapeHtml(s.taskBody || `Od: Karel Příklad (ServiceDesk) <servicedesk@firma-priklad.cz>\nOdesláno: pondělí 19. října 2026 11:46\nKomu: Jana Testovací\nPředmět: ${s.taskSubject}`)}</textarea>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // MODÁL: ŠABLONY E-MAILŮ A PÍSMA (m_outlook_7)
    // ========================================================================
    renderEmailTemplatesModal() {
        const s = this.state;
        const themes = ["Moderní modrý", "Klasický bílý", "Teplý podzim", "Geometrická šedá"];
        return `
            <div class="ol-modal-layer" style="z-index:1350;">
                <div class="ol-dialog-frame" style="width:520px;">
                    <div class="ol-dialog-top">
                        <span>Šablony e-mailů a písma</span>
                        <span style="cursor:pointer;" id="ol-close-etpl">✕</span>
                    </div>
                    <div style="padding:16px 20px; background:#fafafa;">
                        <div style="font-weight:600; margin-bottom:8px;">Vyberte výchozí motiv e-mailů:</div>
                        <div style="border:1px solid #8a8886; background:#fff; margin-bottom:14px;">
                            ${themes.map(t => `
                                <div class="ol-dropdown-item ${s.selectedEmailTemplate === t ? "checked" : ""}" data-ol-etpl="${t}">${t}</div>
                            `).join("")}
                        </div>
                        <div style="display:flex; justify-content:flex-end; gap:8px;">
                            <button class="ol-pill-btn primary" id="ol-save-etpl">OK</button>
                            <button class="ol-pill-btn" id="ol-close-etpl2">Zrušit</button>
                        </div>
                    </div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // MODÁL: MOŽNOSTI APLIKACE OUTLOOK (112950, 113925)
    // ========================================================================
    renderOptionsModal() {
        const s = this.state;
        const ic = this.icon;
        const leftTabs = [
            { id: "general", label: "Obecné" },
            { id: "mail", label: "Pošta" },
            { id: "cal", label: "Kalendář" },
            { id: "groups", label: "Skupiny" },
            { id: "people", label: "Lidé" },
            { id: "tasks", label: "Úkoly" },
            { id: "search", label: "Hledání" },
            { id: "lang", label: "Jazyk" },
            { id: "access", label: "Přístupnost" },
            { id: "adv", label: "Upřesnit" },
            { id: "ribbon", label: "Přizpůsobit pás karet" },
            { id: "qat", label: "Panel nástrojů Rychlý přístup" },
            { id: "addins", label: "Doplňky" },
            { id: "trust", label: "Centrum zabezpečení" }
        ];

        return `
            <div class="ol-modal-layer">
                <div class="ol-dialog-frame" style="width:920px; height:640px;">
                    <div class="ol-dialog-top">
                        <span>Možnosti aplikace Outlook</span>
                        <span style="cursor:pointer;" id="ol-close-options">✕</span>
                    </div>

                    <div style="display:flex; flex:1; overflow:hidden;">
                        <aside style="width:170px; background:#f3f2f1; border-right:1px solid #d2d0ce; padding:4px 0; overflow-y:auto;">
                            ${leftTabs.map(t => `
                                <div style="padding:6px 12px; cursor:pointer; border:1px solid ${s.optionsTab === t.id ? "#323130" : "transparent"}; background:${s.optionsTab === t.id ? "#ffffff" : "transparent"}; font-weight:${s.optionsTab === t.id ? "600" : "400"};" data-ol-opt="${t.id}">
                                    ${t.label}
                                </div>
                            `).join("")}
                        </aside>

                        <div style="flex:1; padding:16px 22px; overflow-y:auto;">
                            ${s.optionsTab === "general" ? `
                                <div style="display:flex; align-items:center; gap:10px; margin-bottom:14px;">
                                    ${ic.settings(22, "#0078d4")}
                                    <span style="font-size:13px;">Obecné možnosti pro práci s Outlookem</span>
                                </div>
                                <div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin-bottom:8px;">Možnosti cloudového úložiště</div>
                                <label style="display:block; margin-bottom:14px;"><input type="checkbox" checked> Ukládat nastavení Outlooku do cloudu</label>

                                <div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin-bottom:8px;">Možnosti uživatelského rozhraní</div>
                                <label style="display:block; margin-bottom:4px;"><input type="radio" name="ui_opt" checked> Optimalizovat pro vzhled</label>
                                <label style="display:block; margin-bottom:8px;"><input type="checkbox" checked> Při výběru zobrazovat minipanel nástrojů</label>

                                <div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin:14px 0 8px;">Vlastní nastavení Microsoft Office</div>
                                <div style="margin-bottom:6px;">Uživatelské jméno: <input type="text" value="Jana Testovací" style="margin-left:12px; padding:3px 6px; width:190px; border:1px solid #8a8886;"></div>
                                <div style="margin-bottom:10px;">Iniciály: <input type="text" value="JT" style="margin-left:66px; padding:3px 6px; width:60px; border:1px solid #8a8886;"></div>
                                <div style="margin-bottom:6px;">Motiv Office: <select style="margin-left:38px; padding:3px 6px; width:140px;"><option>Barevný</option><option>Tmavě šedý</option></select></div>
                            ` : s.optionsTab !== "mail" ? this.renderOptionsExtra(s.optionsTab) : `
                                <div style="display:flex; align-items:center; gap:10px; margin-bottom:14px;">
                                    ${ic.mail(22, "#323130")}
                                    <span style="font-size:13px;">Změna nastavení pro vytvářené a přijímané zprávy</span>
                                </div>
                                <div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin-bottom:10px;">Vytváření zpráv</div>

                                <div style="display:flex; justify-content:space-between; align-items:center; padding:8px 0; border-bottom:1px solid #edebe9;">
                                    <div>Vytvářet zprávy v tomto formátu: <select style="padding:2px 6px;"><option>HTML</option><option>Prostý text</option></select></div>
                                    <button class="ol-pill-btn">Možnosti editoru...</button>
                                </div>

                                <div style="display:flex; justify-content:space-between; align-items:center; padding:10px 0; border-bottom:1px solid #edebe9;">
                                    <div style="display:flex; align-items:center; gap:8px;">${ic.signature(16)} Vytváření nebo změna podpisů zpráv</div>
                                    <button class="ol-pill-btn" id="ol-btn-open-sig" style="border:2px solid #201f1e; font-weight:600;">Podpisy...</button>
                                </div>

                                ${s.signatureEditorOpen ? `
                                    <div style="background:#f3f9fd; border:1px solid #0078d4; padding:10px; margin:8px 0; border-radius:3px;">
                                        <div style="font-weight:600; margin-bottom:4px;">Upravit podpis (Jana Testovací):</div>
                                        <textarea id="ol-sig-textarea" style="width:100%; height:72px; padding:6px; font-family:inherit; font-size:12px;">${this.escapeHtml(s.signatureText)}</textarea>
                                        <button class="ol-pill-btn primary" id="ol-save-sig-btn" style="margin-top:6px;">Uložit podpis</button>
                                    </div>
                                ` : ""}

                                <div style="display:flex; justify-content:space-between; align-items:center; padding:10px 0; border-bottom:1px solid #edebe9;">
                                    <div>Pomocí šablon e-mailu můžete změnit výchozí písmo, styly, barvy a pozadí.</div>
                                    <button class="ol-pill-btn" id="ol-btn-email-templates">Šablony e-mailů a písma...</button>
                                </div>

                                <div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin:14px 0 8px;">Doručení zprávy</div>
                                <label style="display:block; margin-bottom:4px;"><input type="checkbox" checked> Přehrávat zvuk</label>
                                <label style="display:block; margin-bottom:4px;"><input type="checkbox" checked> Zobrazovat upozornění na ploše</label>
                            `}
                        </div>
                    </div>

                    <div style="padding:10px 16px; border-top:1px solid #d2d0ce; display:flex; justify-content:flex-end; gap:8px; background:#f8f8f8;">
                        <button class="ol-pill-btn" id="ol-ok-options" style="min-width:80px; border:1.5px solid #201f1e;">OK</button>
                        <button class="ol-pill-btn" id="ol-close-options2" style="min-width:80px;">Zrušit</button>
                    </div>
                </div>
            </div>
        `;
    },

    renderOptionsExtra(id) {
        const h = t => `<div style="font-weight:600; color:#323130; border-bottom:1px solid #edebe9; padding-bottom:3px; margin:14px 0 8px;">${t}</div>`;
        const cb = (t, checked = true) => `<label style="display:block; margin-bottom:5px;"><input type="checkbox" ${checked ? "checked" : ""}> ${t}</label>`;
        const rb = (t, checked = false, name = "g") => `<label style="display:block; margin-bottom:5px;"><input type="radio" name="${name}" ${checked ? "checked" : ""}> ${t}</label>`;
        const row = (label, input) => `<div style="margin-bottom:8px;">${label}<span style="margin-left:10px;">${input}</span></div>`;
        const sel = (opts, w = 160) => `<select style="padding:2px 6px; width:${w}px;">${opts.map(o => `<option>${o}</option>`).join("")}</select>`;
        const labels = {
            cal: ["Možnosti kalendáře", `${h("Pracovní doba")}${row("Pracovní hodiny:", '<input type="text" value="8:00 – 17:00" style="width:140px; padding:2px 6px;">')}${cb("Automaticky přidávat schůzky online", false)}${row("Výchozí délka:", sel(["30 minut", "15 minut", "60 minut"], 120))}`],
            groups: ["Možnosti skupin", `${h("Oznámení")}${cb("Upozornit mě na nové členy skupiny", false)}${h("Přílohy")}${rb("Uložit do skupiny", true, "att")}${rb("Poslat e-mailem", false, "att")}`],
            people: ["Možnosti kontaktů a lidí", `${h("Zobrazení jmen")}${row("Pořadí jmen:", sel(["Křestní jméno, příjmení", "Příjmení, křestní jméno"], 200))}${cb("Zobrazovat fotografie kontaktů", true)}`],
            tasks: ["Možnosti úkolů", `${h("Výchozí nastavení")}${row("Výchozí čas připomenutí:", '<input type="text" value="10:00" style="width:80px; padding:2px 6px;">')}${cb("Zobrazit úkoly v zobrazení Můj den", true)}`],
            search: ["Možnosti hledání", `${h("Výsledky")}${rb("Hledat ve všech složkách", true, "scope")}${rb("Hledat jen v aktuální složce", false, "scope")}${cb("Zvýraznit výsledky hledání", true)}`],
            lang: ["Jazykové možnosti", `${h("Jazyk rozhraní")}<div style="border:1px solid #8a8886; background:#fff; padding:4px;"><div style="padding:3px 6px; background:#deecf9;">Čeština (výchozí)</div><div style="padding:3px 6px;">English (United States)</div></div>`],
            access: ["Možnosti usnadnění přístupu", `${h("Kontrola přístupnosti")}${cb("Kontrolovat přístupnost při vytváření zprávy", true)}${cb("Zvýraznit zaměření klávesnicí", true)}`],
            adv: ["Upřesnit", `${h("Podokno pro čtení")}${cb("Označit zprávy jako přečtené při zobrazení", true)}${h("Připomenutí")}${cb("Přehrát zvuk připomenutí", true)}`],
            ribbon: ["Přizpůsobení pásu karet", `${h("Aktivní karty")}${cb("Domů", true)}${cb("Posílání a příjem", true)}${cb("Složka", true)}${cb("Zobrazení", true)}${cb("Nápověda", true)}`],
            qat: ["Panel nástrojů Rychlý přístup", `${h("Příkazy")}${cb("Uložit", true)}${cb("Zpět", true)}${cb("Opakovat", false)}`],
            addins: ["Doplňky", `${h("Aktivní doplňky")}<div style="border:1px solid #d2d0ce; padding:6px;">Microsoft Copilot<br>Microsoft To Do<br>My Templates</div>`],
            trust: ["Centrum zabezpečení", `${h("Ochrana")}${cb("Blokovat externí obsah v e-mailech", true)}${cb("Zobrazovat varování u podezřelých odkazů", true)}`]
        };
        const pair = labels[id] || ["Nastavení", ""];
        return `<div style="font-size:13px; font-weight:600; margin-bottom:10px;">${pair[0]}</div>${pair[1]}`;
    },

    // ========================================================================
    // MODÁL: AUTOMATICKÉ ODPOVĚDI (114023.png)
    // ========================================================================
    renderAutoReplyModal() {
        const s = this.state;
        const ic = this.icon;
        const activeText = s.autoReplyTab === "internal" ? s.autoReplyText : s.autoReplyExternalText;
        return `
            <div class="ol-modal-layer">
                <div class="ol-dialog-frame" style="width:575px;">
                    <div class="ol-dialog-top">
                        <span>Automatické odpovědi – jana.testovaci@firma-priklad.cz</span>
                        <span style="cursor:pointer;" id="ol-close-autoreply">✕</span>
                    </div>

                    <div style="padding:14px 18px; background:#f8f8f8;">
                        <div style="margin-bottom:6px;">
                            <label style="cursor:pointer; font-weight:600;">
                                <input type="radio" name="ar_mode" value="off" id="ol-radio-autoreply-off" ${!s.autoReplyEnabled ? "checked" : ""}> Neposílat automatické odpovědi
                            </label>
                        </div>
                        <div style="margin-bottom:12px;">
                            <label style="cursor:pointer; font-weight:600;">
                                <input type="radio" name="ar_mode" value="on" id="ol-radio-autoreply-on" ${s.autoReplyEnabled ? "checked" : ""}> Posílat automatické odpovědi
                            </label>
                            <div style="padding-left:22px; margin-top:6px; color:${s.autoReplyUseRange ? "#201f1e" : "#605e5c"};">
                                <label style="cursor:pointer;"><input type="checkbox" id="ol-ar-use-range" ${s.autoReplyUseRange ? "checked" : ""}> Posílat jenom během tohoto časového intervalu:</label>
                                <div style="display:flex; align-items:center; gap:8px; margin-top:6px;">
                                    <span style="width:85px;">Počáteční čas:</span>
                                    <input type="text" id="ol-ar-start-date" value="${this.escapeHtml(s.autoReplyStartDate)}" ${s.autoReplyUseRange ? "" : "disabled"} style="width:125px; padding:2px 6px; border:1px solid #c8c6c4;">
                                    <input type="text" id="ol-ar-start-time" value="${this.escapeHtml(s.autoReplyStartTime)}" ${s.autoReplyUseRange ? "" : "disabled"} style="width:70px; padding:2px 6px; border:1px solid #c8c6c4;">
                                </div>
                                <div style="display:flex; align-items:center; gap:8px; margin-top:4px;">
                                    <span style="width:85px;">Koncový čas:</span>
                                    <input type="text" id="ol-ar-end-date" value="${this.escapeHtml(s.autoReplyEndDate)}" ${s.autoReplyUseRange ? "" : "disabled"} style="width:125px; padding:2px 6px; border:1px solid #c8c6c4;">
                                    <input type="text" id="ol-ar-end-time" value="${this.escapeHtml(s.autoReplyEndTime)}" ${s.autoReplyUseRange ? "" : "disabled"} style="width:70px; padding:2px 6px; border:1px solid #c8c6c4;">
                                </div>
                            </div>
                        </div>

                        <div style="color:#605e5c; font-size:11.5px; margin-bottom:6px;">Automaticky odpovědět každému odesílateli jednou pomocí následujících zpráv:</div>

                        <div class="ol-tab-strip">
                            <button class="ol-tab-btn ${s.autoReplyTab === "internal" ? "active" : ""}" data-ol-ar-tab="internal">${ic.users(13)} Uvnitř organizace</button>
                            <button class="ol-tab-btn ${s.autoReplyTab === "external" ? "active" : ""}" data-ol-ar-tab="external">${ic.cloud(13)} Mimo organizaci</button>
                        </div>

                        <div class="ol-ar-box">
                            <div class="ol-ar-toolbar">
                                <select style="font-size:11px;"><option>Tahoma</option></select>
                                <select style="font-size:11px;"><option>10</option></select>
                                <b>B</b><i>I</i><u>U</u><span>≡</span>
                            </div>
                            <textarea id="ol-ar-textarea" style="width:100%; height:145px; border:none; outline:none; padding:8px; font-family:Tahoma, sans-serif; font-size:12px; resize:none;">${this.escapeHtml(activeText)}</textarea>
                        </div>

                        <div style="display:flex; justify-content:space-between; align-items:center; margin-top:14px;">
                            <button class="ol-pill-btn" id="ol-ar-rules-btn" style="min-width:85px;">Pravidla...</button>
                            <div style="display:flex; gap:8px;">
                                <button class="ol-pill-btn primary" id="ol-save-autoreply" style="min-width:85px;">OK</button>
                                <button class="ol-pill-btn" id="ol-close-autoreply2" style="min-width:85px;">Zrušit</button>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // OBSLUHA UDÁLOSTÍ
    // ========================================================================
    bindEvents() {
        const c = this.container;
        const s = this.state;

        // Navigace v levé liště a kartách
        c.querySelectorAll("[data-ol-rail]").forEach(btn => {
            btn.addEventListener("click", () => {
                s.activeRail = btn.getAttribute("data-ol-rail");
                s.dropdown = null;
                this.render();
            });
        });

        c.querySelectorAll("[data-ol-tab]").forEach(t => {
            t.addEventListener("click", () => {
                s.activeTab = t.getAttribute("data-ol-tab");
                if (s.activeRail !== "mail" && s.activeRail !== "calendar") s.activeRail = "mail";
                s.dropdown = null;
                this.render();
            });
        });

        // Skládací sekce složek a datumové skupiny
        c.querySelectorAll("[data-ol-fsec]").forEach(h => {
            h.addEventListener("click", () => {
                const key = h.getAttribute("data-ol-fsec");
                if (key === "fav") s.favOpen = !s.favOpen;
                else s.accOpen = !s.accOpen;
                this.render();
            });
        });

        c.querySelectorAll("[data-ol-group]").forEach(g => {
            g.addEventListener("click", () => {
                const name = g.getAttribute("data-ol-group");
                const idx = s.collapsedGroups.indexOf(name);
                if (idx >= 0) s.collapsedGroups.splice(idx, 1);
                else s.collapsedGroups.push(name);
                this.render();
            });
        });

        // Složky a šipky pro podsložky
        c.querySelectorAll("[data-ol-folder]").forEach(f => {
            f.addEventListener("click", () => {
                s.activeFolder = f.getAttribute("data-ol-folder");
                s.activeRail = "mail";
                s.selectedMailId = null;
                this.render();
            });
        });

        c.querySelectorAll("[data-ol-fexp]").forEach(ch => {
            ch.addEventListener("click", (e) => {
                e.stopPropagation();
                const name = ch.getAttribute("data-ol-fexp");
                s.expandedFolders[name] = !s.expandedFolders[name];
                this.render();
            });
        });

        // Vyhledávání (m_outlook_6)
        const searchInput = c.querySelector("#ol-search-input");
        searchInput?.addEventListener("input", (e) => {
            s.searchTerm = e.target.value;
        });
        searchInput?.addEventListener("keydown", (e) => {
            if (e.key !== "Enter") return;
            s.searchTerm = e.target.value.trim();
            s.activeRail = "mail";
            this.render();
            if (s.searchTerm) {
                this.emit("outlook_search", { term: s.searchTerm });
            }
        });
        c.querySelector("#ol-search-clear")?.addEventListener("click", () => {
            s.searchTerm = "";
            this.render();
        });
        c.querySelector("[data-ol-clear-search]")?.addEventListener("click", () => {
            s.searchTerm = "";
            this.render();
        });
        c.querySelectorAll("[data-ol-rm-advf]").forEach(btn => {
            btn.addEventListener("click", () => {
                const k = btn.getAttribute("data-ol-rm-advf");
                if (k in s.advFilters) s.advFilters[k] = false;
                this.render();
            });
        });

        // Zoom slider
        c.querySelector("#ol-zoom-range")?.addEventListener("input", (e) => {
            s.zoomLevel = Number(e.target.value) || 100;
            this.render();
        });

        // QAT sync / Top Copilot / Avatar
        c.querySelector("#ol-qat-sync")?.addEventListener("click", () => this.info("Všechny složky byly aktualizovány."));
        c.querySelector("#ol-top-copilot")?.addEventListener("click", () => { s.activeRail = "copilot"; this.render(); });
        c.querySelector("#ol-top-avatar")?.addEventListener("click", () => { s.backstageOpen = true; s.backstageContext = "main"; this.render(); });

        // Nápověda a To Do
        c.querySelectorAll("[data-ol-course-task]").forEach(t => {
            t.addEventListener("click", () => {
                s.helpMissionId = t.getAttribute("data-ol-course-task");
                s.helpShowHint = false;
                s.helpOpen = true;
                this.render();
            });
        });
        c.querySelector("#ol-help-open")?.addEventListener("click", () => {
            s.helpOpen = !s.helpOpen;
            s.helpMissionId = null;
            s.helpShowHint = false;
            this.render();
        });
        c.querySelector("#ol-help-close")?.addEventListener("click", () => { s.helpOpen = false; this.render(); });
        c.querySelector("#ol-help-hint-toggle")?.addEventListener("click", () => { s.helpShowHint = true; this.render(); });
        c.querySelectorAll("[data-ol-help-mission]").forEach(h => {
            h.addEventListener("click", () => {
                s.helpMissionId = h.getAttribute("data-ol-help-mission");
                s.helpShowHint = false;
                this.render();
            });
        });

        c.querySelectorAll("[data-ol-todolist]").forEach(l => {
            l.addEventListener("click", () => { s.todoList = l.getAttribute("data-ol-todolist"); this.render(); });
        });
        c.querySelectorAll("[data-ol-todo]").forEach(t => {
            t.addEventListener("click", () => {
                const item = s.todos.find(x => String(x.id) === t.getAttribute("data-ol-todo"));
                if (item) item.done = !item.done;
                this.render();
            });
        });
        const addTodo = () => {
            const val = c.querySelector("#ol-todo-input")?.value.trim();
            if (!val) return;
            s.todos.push({ id: Date.now(), title: val, done: false, list: s.todoList });
            this.render();
        };
        c.querySelector("#ol-todo-add-btn")?.addEventListener("click", addTodo);
        c.querySelector("#ol-todo-input")?.addEventListener("keydown", (e) => { if (e.key === "Enter") addTodo(); });

        const sendCopilot = () => {
            const val = c.querySelector("#ol-cop-input")?.value.trim();
            if (!val) return;
            s.copilotMessages.push({ role: "user", text: val });
            s.copilotMessages.push({ role: "bot", text: "Děkuji za dotaz. V ukázkovém prostředí Copilot odpovídá jen orientačně." });
            this.render();
        };
        c.querySelector("#ol-cop-send")?.addEventListener("click", sendCopilot);
        c.querySelector("#ol-cop-input")?.addEventListener("keydown", (e) => { if (e.key === "Enter") sendCopilot(); });
        c.querySelector("#ol-cop-new")?.addEventListener("click", () => { s.copilotMessages = []; this.render(); });
        c.querySelector("#ol-help-options")?.addEventListener("click", () => { s.optionsModalOpen = true; this.render(); });

        // Záložky Složka / Zobrazení
        c.querySelector("#ol-folder-markread")?.addEventListener("click", () => {
            this.currentMails().forEach(m => { m.unread = false; });
            this.render();
            this.info("Všechny zprávy ve složce byly označeny jako přečtené.");
        });
        c.querySelector("#ol-view-reverse")?.addEventListener("click", () => {
            s.sortDir = s.sortDir === "desc" ? "asc" : "desc";
            this.render();
        });

        // Filtry seznamu zpráv
        c.querySelectorAll("[data-ol-filter]").forEach(p => {
            p.addEventListener("click", () => {
                s.mailFilter = p.getAttribute("data-ol-filter");
                this.render();
            });
        });

        c.querySelector("#ol-show-preview-link")?.addEventListener("click", () => {
            const first = this.currentMails()[0];
            if (first) {
                s.selectedMailId = first.id;
                first.unread = false;
                this.render();
            }
        });

        // Forms odkaz (m_forms_0)
        c.querySelector("[data-ol-forms-quiz-link]")?.addEventListener("click", (e) => {
            e.preventDefault();
            e.stopPropagation();
            this.callbacks?.onNavigate?.("forms");
        });

        // Hover quick actions na řádcích e-mailů
        c.querySelectorAll("[data-ol-hact]").forEach(btn => {
            btn.addEventListener("click", (e) => {
                e.stopPropagation();
                const act = btn.getAttribute("data-ol-hact");
                const mid = parseInt(btn.getAttribute("data-ol-mid"), 10);
                const mail = this.findMail(mid);
                if (!mail) return;
                if (act === "toggle-read") {
                    mail.unread = !mail.unread;
                } else if (act === "flag") {
                    mail.flag = mail.flag === "followup" ? null : "followup";
                } else if (act === "delete") {
                    this.moveMailToFolder(mid, "Odstraněná pošta");
                    this.info("Zpráva byla přesunuta do Odstraněné pošty.");
                }
                this.render();
            });
        });

        // Kliknutí / pravé tlačítko na e-mail
        c.querySelectorAll("[data-ol-mail]").forEach(row => {
            const id = parseInt(row.getAttribute("data-ol-mail"), 10);
            row.addEventListener("click", () => {
                const mail = this.findMail(id);
                if (mail && mail.unread) mail.unread = false;
                s.selectedMailId = id;
                s.ctxMenu.open = false;
                s.dropdown = null;
                this.render();
            });
            row.addEventListener("contextmenu", (e) => {
                e.preventDefault();
                e.stopPropagation();
                s.selectedMailId = id;
                s.dropdown = null;
                s.ctxMenu = { open: true, x: e.clientX, y: e.clientY, mailId: id, subMenu: null };
                this.render();
            });
        });

        // Podnabídky kontextového menu – BEZ volání this.render() na mouseenter!
        const ctxPopup = c.querySelector(".ol-ctx-popup");
        const openSubmenuInPlace = (item) => {
            const subName = item.getAttribute("data-ol-sub");
            if (!subName) return;
            s.ctxMenu.subMenu = subName;
            c.querySelectorAll("[data-ol-sub]").forEach(el => {
                el.classList.toggle("is-open", el === item);
            });
            const sub = item.querySelector(".ol-ctx-sub");
            if (sub) {
                sub.classList.remove("flip-left", "flip-up");
                const subRect = sub.getBoundingClientRect();
                if (subRect.right > window.innerWidth - 6) sub.classList.add("flip-left");
                if (subRect.bottom > window.innerHeight - 6) sub.classList.add("flip-up");
            }
        };

        c.querySelectorAll("[data-ol-sub]").forEach(item => {
            item.addEventListener("mouseenter", () => openSubmenuInPlace(item));
            item.addEventListener("click", (e) => {
                e.stopPropagation();
                openSubmenuInPlace(item);
            });
        });

        ctxPopup?.querySelectorAll(".ol-ctx-item:not([data-ol-sub])").forEach(item => {
            item.addEventListener("mouseenter", () => {
                if (!item.closest(".ol-ctx-sub")) {
                    s.ctxMenu.subMenu = null;
                    c.querySelectorAll("[data-ol-sub].is-open").forEach(el => el.classList.remove("is-open"));
                }
            });
        });

        // Ribbon Dropdown triggery
        const bindDd = (sel, type) => {
            c.querySelector(sel)?.addEventListener("click", (e) => {
                e.stopPropagation();
                this.openDropdown(type, e.currentTarget);
            });
        };
        bindDd("#ol-ribbon-tags", "tags");
        bindDd("#ol-ribbon-rules", "move");
        bindDd("#ol-btn-filter-adv", "filter");
        bindDd("#ol-list-filter-btn", "filter");
        bindDd("#ol-btn-attach", "attach");
        bindDd("#ol-btn-new-items", "newitems");
        bindDd("#ol-sort-btn", "sort");
        bindDd("#ol-btn-signature", "signature");
        bindDd("#ol-btn-loop", "loop");

        // Výběr barvy kategorie (JEDEN čistý handler pro kontextové menu i Ribbon)
        c.querySelectorAll("[data-ol-cat]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const raw = el.getAttribute("data-ol-cat");
                const mail = this.findMail(s.ctxMenu.mailId || s.selectedMailId) || this.currentMails()[0];
                if (mail) {
                    if (raw === "clear") {
                        mail.category = null;
                    } else {
                        const [name, color, bg] = raw.split("|");
                        mail.category = { name, color, bg };
                    }
                }
                s.ctxMenu.open = false;
                s.ctxMenu.subMenu = null;
                s.dropdown = null;
                this.render();
                if (raw !== "clear") {
                    this.emitCategoryAction();
                } else {
                    this.info("Všechny kategorie byly u zprávy vymazány.");
                }
            });
        });

        // Zpracovat (vlajka / připomenutí -> okno Úkolu)
        c.querySelectorAll("[data-ol-follow]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const mode = el.getAttribute("data-ol-follow");
                const mail = this.findMail(s.ctxMenu.mailId || s.selectedMailId) || this.currentMails()[0];
                if (mail) {
                    if (mode === "clear") mail.flag = null;
                    else if (mode === "done") mail.flag = "done";
                    else mail.flag = "followup";
                }
                s.ctxMenu.open = false;
                s.ctxMenu.subMenu = null;
                s.dropdown = null;
                if (mode !== "done" && mode !== "clear" && mail) {
                    s.taskSubject = mail.subject;
                    s.taskReminderEnabled = mode === "reminder" || mode === "custom";
                    s.taskReminderTime = s.taskReminderEnabled ? "09:00" : "Nikdy";
                    s.taskBody = `Od: ${mail.sender} <${mail.email}>\nKomu: Jana Testovací\nPředmět: ${mail.subject}`;
                    s.taskWindowOpen = true;
                }
                this.render();
                if (mode !== "clear") {
                    this.emit("outlook_context_workflow");
                }
            });
        });

        // Přesunout do složky (Context menu & Ribbon)
        c.querySelectorAll("[data-ol-move]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const target = el.getAttribute("data-ol-move");
                const mail = this.findMail(s.ctxMenu.mailId || s.selectedMailId) || this.currentMails()[0];
                if (mail && target) {
                    this.moveMailToFolder(mail.id, target);
                    this.info(`Zpráva byla přesunuta do složky „${target}“.`);
                }
                s.ctxMenu.open = false;
                s.ctxMenu.subMenu = null;
                s.dropdown = null;
                this.render();
                if (target === "Archiv") this.emit("outlook_archive");
                else this.emit("outlook_context_workflow");
            });
        });

        // Pravidla (114547.png)
        c.querySelectorAll("[data-ol-rule]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const mode = el.getAttribute("data-ol-rule");
                s.ctxMenu.open = false;
                s.ctxMenu.subMenu = null;
                s.dropdown = null;
                this.render();
                if (mode === "create_rule") {
                    this.emit("outlook_create_rule");
                }
                this.emit("outlook_context_workflow");
                this.info("Pravidlo pro automatické zpracování e-mailů bylo připraveno.");
            });
        });

        // Pokročilé filtry (m_outlook_11)
        c.querySelectorAll("[data-ol-advf]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const key = el.getAttribute("data-ol-advf");
                if (key === "reset") {
                    Object.keys(s.advFilters).forEach(k => { s.advFilters[k] = false; });
                } else if (key in s.advFilters) {
                    s.advFilters[key] = !s.advFilters[key];
                }
                s.dropdown = null;
                this.render();
                if (key !== "reset") {
                    this.emit("outlook_advanced_filter", { filter: key });
                }
            });
        });

        // Řazení seznamu
        c.querySelectorAll("[data-ol-sort]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const val = el.getAttribute("data-ol-sort");
                if (val === "toggleDir") s.sortDir = s.sortDir === "desc" ? "asc" : "desc";
                else s.sortBy = val;
                s.dropdown = null;
                this.render();
            });
        });

        // Připojení souboru (m_outlook_4)
        c.querySelectorAll("[data-ol-attach]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const fileName = el.getAttribute("data-ol-attach");
                if (fileName && !s.attachments.includes(fileName)) {
                    s.attachments.push(fileName);
                }
                s.dropdown = null;
                this.render();
                this.emit("outlook_attach_file", { file: fileName });
                this.info(`Příloha „${fileName}“ byla připojena ke zprávě.`);
            });
        });
        c.querySelectorAll("[data-ol-rm-att]").forEach(btn => {
            btn.addEventListener("click", () => {
                const idx = parseInt(btn.getAttribute("data-ol-rm-att"), 10);
                if (!Number.isNaN(idx)) s.attachments.splice(idx, 1);
                this.render();
            });
        });

        // Položky dropdownu (New Items, Toggle Read, Signature, Loop)
        c.querySelectorAll("[data-ol-dd-act]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const act = el.getAttribute("data-ol-dd-act");
                s.dropdown = null;
                if (act === "new-mail") s.composeWindowOpen = true;
                else if (act === "new-meeting") s.meetingWindowOpen = true;
                else if (act === "new-task") { s.taskSubject = "Nový úkol"; s.taskWindowOpen = true; }
                else if (act === "toggle-read") {
                    const m = this.findMail(s.selectedMailId) || this.currentMails()[0];
                    if (m) m.unread = !m.unread;
                } else if (act === "insert-sig") {
                    s.composeBody = `${s.composeBody}\n\n--\n${s.signatureText}`.trim();
                } else if (act === "open-sig-opts") {
                    s.optionsModalOpen = true;
                    s.optionsTab = "mail";
                    s.signatureEditorOpen = true;
                } else if (act === "insert-loop-list") {
                    s.composeBody = `${s.composeBody}\n\n[Loop: Seznam úkolů]\n- Zkontrolovat podklady\n- Potvrdit termín`.trim();
                } else if (act === "insert-loop-notes") {
                    s.composeBody = `${s.composeBody}\n\n[Loop: Poznámky ze schůzky]\n• Agenda:\n• Závěry:`.trim();
                } else if (act === "insert-loop-table") {
                    s.composeBody = `${s.composeBody}\n\n[Loop: Tabulka] | Úkol | Odpovědná osoba | Termín |`.trim();
                }
                this.render();
            });
        });

        // Všech 19 položek kontextového menu
        const openReplyCompose = (mode, mail) => {
            if (!mail) return;
            const prefix = mode === "forward" ? "FW: " : "RE: ";
            s.composeTo = mode === "forward" ? "" : mail.email;
            s.composeCc = mode === "replyAll" ? "tym@firma-priklad.cz" : "";
            s.composeSubject = mail.subject.startsWith(prefix) ? mail.subject : `${prefix}${mail.subject}`;
            s.composeBody = `\n\n--- Původní zpráva ---\nOd: ${mail.sender}\nPředmět: ${mail.subject}`;
            s.composeWindowOpen = true;
            s.ctxMenu.open = false;
            this.render();
        };

        const archiveMail = (mailId) => {
            const mail = this.findMail(mailId) || this.currentMails()[0];
            if (!mail) {
                this.info("Nejprve vyberte zprávu k archivaci.");
                return;
            }
            this.moveMailToFolder(mail.id, "Archiv");
            s.ctxMenu.open = false;
            this.render();
            this.emit("outlook_archive");
            this.info("Zpráva byla přesunuta do složky Archiv.");
        };

        c.querySelectorAll("[data-ol-ctx]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const act = el.getAttribute("data-ol-ctx");
                const mail = this.findMail(s.ctxMenu.mailId) || this.currentMails()[0];
                s.ctxMenu.open = false;
                s.ctxMenu.subMenu = null;
                if (act === "copy") this.info("Zpráva byla zkopírována do schránky.");
                else if (act === "print") this.info("Zpráva byla odeslána na výchozí tiskárnu (simulace).");
                else if (act === "reply" || act === "replyAll" || act === "forward") { openReplyCompose(act, mail); return; }
                else if (act === "toggle-read" && mail) mail.unread = !mail.unread;
                else if (act === "delete" && mail) { this.moveMailToFolder(mail.id, "Odstraněná pošta"); this.info("Zpráva byla odstraněna."); }
                else if (act === "archive") { archiveMail(mail?.id); return; }
                else if (act === "onenote") this.info("Zpráva byla odeslána do OneNotu.");
                else if (act === "ignore" && mail) { this.moveMailToFolder(mail.id, "Odstraněná pošta"); this.info("Konverzace bude ignorována."); }
                else if (act === "block-sender") this.info("Odesílatel byl přidán do blokovaných odesílatelů.");
                else if (act === "safe-sender") this.info("Odesílatel byl přidán mezi důvěryhodné.");
                else if (act === "all-cats") this.info("Správa všech kategorií je dostupná v záložce Značky.");
                else if (act === "quick-click") this.info("Rychlé kliknutí bylo nastaveno na Červenou kategorii.");
                else if (act === "policy") this.info("Zásada uchovávání zůstala na výchozí hodnotě.");
                else if (act === "related" && mail) { s.searchTerm = mail.sender.split(" ")[0]; this.emit("outlook_search", { term: s.searchTerm }); }
                else if (act === "quicksteps") this.info("Rychlý krok byl proveden.");
                this.render();
            });
        });

        // Ribbon tlačítka akcí
        c.querySelector("#ol-btn-archive")?.addEventListener("click", () => archiveMail(s.selectedMailId));
        c.querySelector("#ol-rp-archive")?.addEventListener("click", () => archiveMail(s.selectedMailId));
        c.querySelector("#ol-btn-del-mail")?.addEventListener("click", () => {
            const mail = this.findMail(s.selectedMailId) || this.currentMails()[0];
            if (!mail) return;
            this.moveMailToFolder(mail.id, "Odstraněná pošta");
            this.render();
            this.info("Zpráva byla přesunuta do Odstraněné pošty.");
        });
        c.querySelectorAll("[data-ol-quick-reply]").forEach(btn => {
            btn.addEventListener("click", () => {
                const mail = this.findMail(s.selectedMailId) || this.currentMails()[0];
                openReplyCompose(btn.getAttribute("data-ol-quick-reply"), mail);
            });
        });
        c.querySelector("#ol-rp-react")?.addEventListener("click", () => this.info("Reakce 👍 byla přidána ke zprávě."));
        c.querySelector("#ol-rp-translate")?.addEventListener("click", () => {
            if (s.selectedMailId != null) s.translatedIds[s.selectedMailId] = true;
            this.render();
        });
        c.querySelector("#ol-rp-never-translate")?.addEventListener("click", () => this.info("Angličtina byla přidána mezi jazyky bez automatického překladu."));
        c.querySelector("#ol-rb-teams")?.addEventListener("click", () => this.info("Odkaz na e-mail byl připraven ke sdílení do Microsoft Teams."));
        c.querySelector("#ol-rb-readaloud")?.addEventListener("click", () => this.info("Funkce Číst nahlas byla spuštěna (simulace)."));
        c.querySelector("#ol-rb-translate")?.addEventListener("click", () => {
            if (s.selectedMailId != null) s.translatedIds[s.selectedMailId] = true;
            this.render();
        });
        c.querySelector("#ol-rb-apps")?.addEventListener("click", () => { s.activeRail = "apps"; this.render(); });

        // Okno úkolu (Task)
        const saveTask = () => {
            s.taskWindowOpen = false;
            this.render();
            this.emit("outlook_context_workflow");
            this.emit("outlook_create_task");
            this.info("Úkol byl uložen do seznamu Úkoly.");
        };
        c.querySelector("#ol-save-task")?.addEventListener("click", saveTask);
        c.querySelector("#ol-save-task2")?.addEventListener("click", saveTask);
        c.querySelector("#ol-del-task")?.addEventListener("click", () => { s.taskWindowOpen = false; this.render(); this.info("Úkol byl zrušen."); });
        c.querySelector("#ol-close-task")?.addEventListener("click", () => { s.taskWindowOpen = false; this.render(); });
        c.querySelector("#ol-task-subject")?.addEventListener("input", (e) => { s.taskSubject = e.target.value; });
        c.querySelector("#ol-task-status")?.addEventListener("change", (e) => { s.taskStatus = e.target.value; });
        c.querySelector("#ol-task-prio")?.addEventListener("change", (e) => { s.taskPriority = e.target.value; });
        c.querySelector("#ol-task-pct")?.addEventListener("input", (e) => { s.taskPct = e.target.value; });
        c.querySelector("#ol-task-rem-chk")?.addEventListener("change", (e) => { s.taskReminderEnabled = e.target.checked; this.render(); });
        c.querySelector("#ol-task-body")?.addEventListener("input", (e) => { s.taskBody = e.target.value; });

        // Backstage menu SOUBOR
        c.querySelector("#ol-btn-file-main")?.addEventListener("click", () => { s.backstageOpen = true; s.backstageContext = "main"; this.render(); });
        c.querySelector("#ol-btn-file-compose")?.addEventListener("click", () => { s.backstageOpen = true; s.backstageContext = "compose"; this.render(); });
        c.querySelectorAll("#ol-bs-back, #ol-bs-back2, #ol-bs-exit").forEach(b => {
            b.addEventListener("click", () => { s.backstageOpen = false; this.render(); });
        });
        c.querySelector("#ol-bs-copilot")?.addEventListener("click", () => { s.backstageOpen = false; s.activeRail = "copilot"; this.render(); });
        c.querySelector("#ol-bs-print")?.addEventListener("click", () => this.info("Tisková úloha byla odeslána (simulace)."));
        c.querySelector("#ol-bs-rules")?.addEventListener("click", () => {
            s.backstageOpen = false;
            this.render();
            this.emit("outlook_context_workflow");
            this.info("Správa pravidel a upozornění byla otevřena.");
        });

        // Automatické odpovědi (m_outlook_0)
        c.querySelector("#ol-bs-autoreply")?.addEventListener("click", () => {
            s.backstageOpen = false;
            s.autoReplyModalOpen = true;
            this.render();
        });
        c.querySelector("#ol-radio-autoreply-off")?.addEventListener("change", () => { s.autoReplyEnabled = false; });
        c.querySelector("#ol-radio-autoreply-on")?.addEventListener("change", () => { s.autoReplyEnabled = true; });
        c.querySelector("#ol-ar-use-range")?.addEventListener("change", (e) => {
            s.autoReplyUseRange = e.target.checked;
            this.render();
        });
        c.querySelectorAll("[data-ol-ar-tab]").forEach(tab => {
            tab.addEventListener("click", () => {
                s.autoReplyTab = tab.getAttribute("data-ol-ar-tab");
                this.render();
            });
        });
        c.querySelector("#ol-ar-textarea")?.addEventListener("input", (e) => {
            if (s.autoReplyTab === "internal") s.autoReplyText = e.target.value;
            else s.autoReplyExternalText = e.target.value;
        });
        c.querySelector("#ol-ar-start-date")?.addEventListener("input", (e) => { s.autoReplyStartDate = e.target.value; });
        c.querySelector("#ol-ar-start-time")?.addEventListener("input", (e) => { s.autoReplyStartTime = e.target.value; });
        c.querySelector("#ol-ar-end-date")?.addEventListener("input", (e) => { s.autoReplyEndDate = e.target.value; });
        c.querySelector("#ol-ar-end-time")?.addEventListener("input", (e) => { s.autoReplyEndTime = e.target.value; });
        c.querySelector("#ol-ar-rules-btn")?.addEventListener("click", () => {
            this.emit("outlook_context_workflow");
            this.info("Pravidla pro automatickou odpověď jsou uložena.");
        });
        c.querySelector("#ol-save-autoreply")?.addEventListener("click", () => {
            const onRadio = c.querySelector("#ol-radio-autoreply-on")?.checked;
            s.autoReplyEnabled = Boolean(onRadio);
            s.autoReplyModalOpen = false;
            this.render();
            if (s.autoReplyEnabled) {
                this.callbacks?.onAction?.({ action: "outlook_autoreply", status: "enabled" });
            } else {
                this.mistake("Přepni v okně přepínač na 'Posílat automatické odpovědi' a klikni na OK!");
            }
        });
        c.querySelectorAll("#ol-close-autoreply, #ol-close-autoreply2").forEach(b => {
            b.addEventListener("click", () => { s.autoReplyModalOpen = false; this.render(); });
        });

        // Možnosti -> Pošta -> Podpisy / Šablony e-mailů (m_outlook_0, m_outlook_7)
        c.querySelector("#ol-bs-open-options")?.addEventListener("click", () => {
            s.backstageOpen = false;
            s.optionsModalOpen = true;
            this.render();
        });
        c.querySelectorAll("[data-ol-opt]").forEach(tab => {
            tab.addEventListener("click", () => { s.optionsTab = tab.getAttribute("data-ol-opt"); this.render(); });
        });
        c.querySelector("#ol-btn-open-sig")?.addEventListener("click", () => { s.signatureEditorOpen = true; this.render(); });
        c.querySelector("#ol-save-sig-btn")?.addEventListener("click", () => {
            s.signatureText = c.querySelector("#ol-sig-textarea")?.value.trim() || "Jana Testovací";
            s.signatureEditorOpen = false;
            s.optionsModalOpen = false;
            this.render();
            this.callbacks?.onAction?.({ action: "save_signature", value: s.signatureText });
            this.callbacks?.onAction?.({ action: "outlook_autoreply", status: "enabled" });
        });
        c.querySelector("#ol-btn-email-templates")?.addEventListener("click", () => {
            s.emailTemplatesModalOpen = true;
            this.render();
            this.emit("outlook_email_templates");
        });
        c.querySelectorAll("[data-ol-etpl]").forEach(el => {
            el.addEventListener("click", () => { s.selectedEmailTemplate = el.getAttribute("data-ol-etpl"); this.render(); });
        });
        c.querySelectorAll("#ol-close-etpl, #ol-close-etpl2, #ol-save-etpl").forEach(b => {
            b.addEventListener("click", () => {
                if (b.id === "ol-save-etpl") this.info(`Motiv „${s.selectedEmailTemplate}“ byl uložen.`);
                s.emailTemplatesModalOpen = false;
                this.render();
            });
        });
        c.querySelectorAll("#ol-close-options, #ol-close-options2, #ol-ok-options").forEach(b => {
            b.addEventListener("click", () => { s.optionsModalOpen = false; this.render(); });
        });

        // Okno Nová zpráva (m_outlook_3, m_outlook_4, m_outlook_9, m_outlook_10)
        c.querySelector("#ol-btn-new-mail")?.addEventListener("click", () => { s.composeWindowOpen = true; this.render(); });
        c.querySelector("#ol-close-compose")?.addEventListener("click", () => { s.composeWindowOpen = false; s.composeAppsOpen = false; s.myTemplatesOpen = false; s.dictating = false; this.render(); });
        c.querySelector("#ol-send-compose")?.addEventListener("click", () => {
            s.composeWindowOpen = false;
            s.dictating = false;
            this.render();
            this.info("E-mail byl odeslán (simulace).");
        });
        c.querySelector("#ol-compose-to")?.addEventListener("input", (e) => { s.composeTo = e.target.value; });
        c.querySelector("#ol-compose-cc")?.addEventListener("input", (e) => { s.composeCc = e.target.value; });
        c.querySelector("#ol-compose-subject")?.addEventListener("input", (e) => { s.composeSubject = e.target.value; });
        c.querySelector("#ol-compose-body")?.addEventListener("input", (e) => { s.composeBody = e.target.value; });
        c.querySelectorAll("[data-ol-ctab]").forEach(el => {
            el.addEventListener("click", () => { s.composeTab = el.getAttribute("data-ol-ctab"); s.dropdown = null; this.render(); });
        });
        c.querySelector("#ol-btn-link")?.addEventListener("click", () => {
            s.composeBody = `${s.composeBody}\nhttps://intranet.firma-priklad.cz`.trim();
            this.render();
        });
        c.querySelector("#ol-btn-dictate")?.addEventListener("click", () => {
            s.dictating = !s.dictating;
            if (s.dictating && !s.composeBody.includes("nadiktováno")) {
                s.composeBody = `${s.composeBody}${s.composeBody ? "\n\n" : ""}Dobrý den, posílám krátké shrnutí z dnešní porady (nadiktováno hlasem).`;
            }
            this.render();
            if (s.dictating) this.emit("outlook_dictate");
        });
        c.querySelector("#ol-stop-dictate")?.addEventListener("click", () => { s.dictating = false; this.render(); });
        c.querySelector("#ol-btn-all-apps")?.addEventListener("click", () => { s.composeAppsOpen = !s.composeAppsOpen; this.render(); });
        c.querySelector("#ol-app-my-templates")?.addEventListener("click", () => {
            s.composeAppsOpen = false;
            s.myTemplatesOpen = true;
            this.render();
            this.emit("outlook_view_templates");
        });
        c.querySelector("#ol-btn-view-templates")?.addEventListener("click", () => {
            s.myTemplatesOpen = !s.myTemplatesOpen;
            this.render();
            if (s.myTemplatesOpen) this.emit("outlook_view_templates");
        });
        c.querySelector("#ol-close-my-templates")?.addEventListener("click", () => { s.myTemplatesOpen = false; this.render(); });
        c.querySelector("#ol-mt-new")?.addEventListener("click", () => this.info("Novou šablonu lze uložit přes Soubor → Uložit jako (*.oft)."));
        c.querySelectorAll("[data-ol-tpl-insert]").forEach(item => {
            const texts = [
                "Dobrý den, omlouvám se, s odpovědí mám zpoždění. Ozvu se do konce dne.",
                "Ahoj, nechceš jít na oběd? Dej vědět, kdy se ti hodí.",
                "Děkuji za zprávu. Na podrobnou odpověď se podívám později."
            ];
            item.addEventListener("click", () => {
                const idx = parseInt(item.getAttribute("data-ol-tpl-insert"), 10);
                s.composeBody = `${s.composeBody}${s.composeBody ? "\n\n" : ""}${texts[idx] || ""}`;
                this.render();
                this.info("Text šablony byl vložen do zprávy.");
            });
        });

        // Dialog Uložit jako (*.oft) (m_outlook_3)
        c.querySelectorAll("#ol-bs-save-as, #ol-bs-save-as2").forEach(b => {
            b.addEventListener("click", () => {
                s.backstageOpen = false;
                s.saveAsDialogOpen = true;
                this.render();
            });
        });
        c.querySelector("#ol-saveas-name")?.addEventListener("input", (e) => { s.saveAsFileName = e.target.value; });
        c.querySelector("#ol-saveas-type")?.addEventListener("change", (e) => {
            s.saveAsFileType = e.target.value;
            s.saveAsFileName = s.saveAsFileType === "oft" ? "Šablona.oft" : (s.saveAsFileType === "txt" ? "Šablona.txt" : (s.saveAsFileType === "htm" ? "Šablona.htm" : "Šablona.msg"));
            this.render();
        });
        c.querySelector("#ol-confirm-saveas")?.addEventListener("click", () => {
            const chosen = c.querySelector("#ol-saveas-type")?.value;
            if (chosen === "oft") {
                s.saveAsDialogOpen = false;
                s.composeWindowOpen = false;
                this.render();
                this.callbacks?.onAction?.({ action: "outlook_save_template", fileType: "oft" });
            } else {
                this.mistake("V rozbalovacím seznamu 'Uložit jako typ' vyber 'Šablona Outlook (*.oft)'!");
            }
        });
        c.querySelectorAll("#ol-close-saveas, #ol-close-saveas2").forEach(b => {
            b.addEventListener("click", () => { s.saveAsDialogOpen = false; this.render(); });
        });

        // Kalendář – přepínače pohledů, checkboxy, posun, Bookings, Sdílet (m_outlook_8, 12, 13)
        c.querySelectorAll("[data-ol-calview]").forEach(b => {
            b.addEventListener("click", () => { s.calViewMode = b.getAttribute("data-ol-calview"); this.render(); });
        });
        c.querySelectorAll("[data-ol-cal-shift]").forEach(b => {
            b.addEventListener("click", () => { s.calWeekOffset += parseInt(b.getAttribute("data-ol-cal-shift"), 10); this.render(); });
        });
        c.querySelectorAll("#ol-cal-today, #ol-cal-today-btn").forEach(b => {
            b.addEventListener("click", () => { s.calWeekOffset = 0; this.render(); });
        });
        c.querySelector("#ol-cal-next7")?.addEventListener("click", () => { s.calWeekOffset += 1; this.render(); });
        c.querySelectorAll("[data-ol-calchk]").forEach(chk => {
            chk.addEventListener("change", (e) => { s.calChecks[chk.getAttribute("data-ol-calchk")] = e.target.checked; this.render(); });
        });
        c.querySelector("#ol-btn-bookings")?.addEventListener("click", () => {
            s.bookingsOpen = true;
            this.render();
            this.emit("outlook_bookings");
        });
        c.querySelectorAll("#ol-close-bookings, #ol-close-bookings2").forEach(b => {
            b.addEventListener("click", () => { s.bookingsOpen = false; this.render(); });
        });
        c.querySelector("#ol-copy-bookings")?.addEventListener("click", () => {
            s.bookingsOpen = false;
            this.render();
            this.info("Odkaz na stránku Bookings byl zkopírován do schránky.");
        });
        c.querySelector("#ol-btn-share-cal")?.addEventListener("click", () => {
            s.shareCalOpen = true;
            this.render();
        });
        c.querySelector("#ol-sharecal-email")?.addEventListener("input", (e) => { s.shareCalEmail = e.target.value; });
        c.querySelector("#ol-sharecal-perm")?.addEventListener("change", (e) => { s.shareCalPerm = e.target.value; });
        c.querySelector("#ol-confirm-sharecal")?.addEventListener("click", () => {
            s.shareCalOpen = false;
            this.render();
            this.emit("outlook_share_calendar");
            this.info(`Kalendář byl nasdílen s uživatelem ${s.shareCalEmail}.`);
        });
        c.querySelectorAll("#ol-close-sharecal, #ol-close-sharecal2").forEach(b => {
            b.addEventListener("click", () => { s.shareCalOpen = false; this.render(); });
        });

        // Události a okno Nová schůzka (m_outlook_2)
        c.querySelectorAll("#ol-btn-new-meeting, #ol-btn-new-meeting2, #ol-btn-teams-meeting, #ol-btn-instant-meeting, [data-ol-cal-cell]").forEach(el => {
            el.addEventListener("click", () => {
                s.meetingWindowOpen = true;
                this.render();
            });
        });
        c.querySelector("#ol-close-meeting")?.addEventListener("click", () => { s.meetingWindowOpen = false; s.autoPickMenuOpen = false; this.render(); });
        c.querySelector("#ol-meeting-del")?.addEventListener("click", () => { s.meetingWindowOpen = false; this.render(); this.info("Koncept schůzky byl odstraněn."); });
        c.querySelector("#ol-meeting-toggle-teams")?.addEventListener("click", () => {
            s.meetingTeamsEnabled = !s.meetingTeamsEnabled;
            const teamsBlock = "Schůzka v Microsoft Teams\nPřipojit se: https://teams.example.com/meet/0000000000000?p=ukazka\nID schůzky: 339 724 107 071 576 5\nPřístupový kód: BE7Lv3Pw";
            if (s.meetingTeamsEnabled && !s.meetingBody.includes("teams.example.com")) {
                s.meetingBody = `${s.meetingBody}${s.meetingBody ? "\n\n" : ""}${teamsBlock}`;
            } else if (!s.meetingTeamsEnabled) {
                s.meetingBody = s.meetingBody.replace(teamsBlock, "").trim();
            }
            this.render();
        });
        c.querySelector("#ol-meeting-title")?.addEventListener("input", (e) => { s.meetingTitle = e.target.value; });
        c.querySelector("#ol-meeting-req")?.addEventListener("input", (e) => { s.meetingReq = e.target.value; });
        c.querySelector("#ol-meeting-opt")?.addEventListener("input", (e) => { s.meetingOpt = e.target.value; });
        c.querySelector("#ol-meeting-body")?.addEventListener("input", (e) => { s.meetingBody = e.target.value; });
        c.querySelector("#ol-meeting-start-time")?.addEventListener("change", (e) => { s.selectedTimeSlot = e.target.value || null; this.render(); });
        c.querySelector("#ol-toggle-rooms-btn")?.addEventListener("click", () => { s.roomsPanelOpen = !s.roomsPanelOpen; this.render(); });
        c.querySelector("#ol-close-rooms-panel")?.addEventListener("click", () => { s.roomsPanelOpen = false; this.render(); });
        c.querySelector("#ol-sched-open-rooms")?.addEventListener("click", () => { s.meetingTab = "appointment"; s.roomsPanelOpen = true; this.render(); });
        c.querySelector("#ol-clear-room-filters")?.addEventListener("click", () => {
            s.roomFilterCap = "all"; s.roomFilterFloor = "all"; s.roomFilterFeat = "all"; this.render();
        });
        c.querySelector("#ol-room-cap")?.addEventListener("change", (e) => { s.roomFilterCap = e.target.value; this.render(); });
        c.querySelector("#ol-room-floor")?.addEventListener("change", (e) => { s.roomFilterFloor = e.target.value; this.render(); });
        c.querySelector("#ol-room-feat")?.addEventListener("change", (e) => { s.roomFilterFeat = e.target.value; this.render(); });

        c.querySelectorAll("[data-ol-mtab]").forEach(t => {
            t.addEventListener("click", () => { s.meetingTab = t.getAttribute("data-ol-mtab"); this.render(); });
        });
        c.querySelector("#ol-switch-to-sched")?.addEventListener("click", () => { s.meetingTab = "scheduling"; this.render(); });
        c.querySelectorAll("[data-ol-room]").forEach(r => {
            r.addEventListener("click", () => { s.selectedRoom = r.getAttribute("data-ol-room"); this.render(); });
        });
        c.querySelectorAll("[data-ol-pickslot]").forEach(sl => {
            sl.addEventListener("click", () => { s.selectedTimeSlot = sl.getAttribute("data-ol-pickslot"); this.render(); });
        });
        c.querySelector("#ol-btn-autopick")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.autoPickMenuOpen = !s.autoPickMenuOpen;
            this.render();
        });
        c.querySelectorAll("[data-ol-autopick]").forEach(ap => {
            ap.addEventListener("click", (e) => {
                e.stopPropagation();
                s.selectedTimeSlot = "11:35";
                s.autoPickMenuOpen = false;
                this.render();
            });
        });
        c.querySelector("#ol-send-meeting")?.addEventListener("click", () => {
            if (s.selectedRoom && s.selectedTimeSlot === "11:35") {
                s.meetingWindowOpen = false;
                this.render();
                this.emit("outlook_schedule_meeting");
            } else if (!s.selectedRoom) {
                this.mistake("Nejprve na kartě Schůzka v pravém panelu 'Místnosti' klikni na volnou zasedací místnost!");
            } else {
                this.mistake("Přepni na 'Pomocník pro plánování' a vyber volný termín 11:35 – 12:00!");
            }
        });

        c.querySelector("#ol-close-calendar-event")?.addEventListener("click", () => { s.selectedCalendarEvent = null; this.render(); });
        c.querySelector("#ol-ev-open-cal")?.addEventListener("click", () => { s.selectedCalendarEvent = null; s.activeRail = "calendar"; this.render(); });
        c.querySelectorAll("[data-ol-calendar-event]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                s.selectedCalendarEvent = {
                    title: el.dataset.olCalendarEvent,
                    time: el.dataset.olEventTime,
                    date: el.dataset.olEventDate
                };
                this.render();
                this.emit("outlook_calendar_open");
            });
        });
    }
};
