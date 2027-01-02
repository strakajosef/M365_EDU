/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT ONEDRIVE + PLOCHA WINDOWS 11 (onedrive.js)
 * 1:1 upgrade: Web (Chrome), Right-Click (Moje soubory), Teams Embedded, Outlook
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

window.SandboxModules.onedrive = {
    state: null,
    container: null,
    callbacks: null,
    mission: null,
    _docClickHandler: null,
    _docKeyHandler: null,

    init(container, mission, callbacks) {
        this.mission = mission || null;
        this.initStateOnly(container, callbacks);
        this.attachGlobalListeners();
        this.render();
    },

    initEmbedded(hostEnv, callbacks, container, mission) {
        if (!this.state) {
            this.initStateOnly(container, callbacks);
        }
        this.state.environment = hostEnv || "teams";
        if (callbacks) this.callbacks = callbacks;
        if (container) this.container = container;
        if (mission !== undefined) this.mission = mission;
        this.attachGlobalListeners();
    },

    initStateOnly(container, callbacks) {
        this.container = container;
        this.callbacks = callbacks;

        this.state = {
            environment: "desktop", // 'desktop' | 'teams' | 'outlook' | 'chrome'
            outlookOneDriveLoaded: false,
            outlookAppsFlyoutOpen: false,
            outlookNewToggle: false,

            activeSection: "home", // 'home' | 'my_files' | 'shared' | 'favorites' | 'libraries_overview' | 'library' | 'trash' | 'people' | 'meetings' | 'media'
            activeLibraryName: null,
            currentFolderId: null, // folder drill-down inside my_files
            sharedSubTab: "with_me", // 'with_me' | 'by_me'
            activePersonFilter: null,

            typeFilter: "all",
            searchQuery: "",
            searchScope: "all", // 'all' | 'my_files' | 'current_folder'
            searchScopeOpen: false,
            nameFilterQuery: "",
            sortBy: "modified", // 'name' | 'modified' | 'owner' | 'size' | 'sharing'
            sortDir: "desc", // 'asc' | 'desc'

            selectedFileId: "f_legacy",
            detailsDrawerOpen: false,

            createMenuOpen: false,
            uploadModalOpen: false,
            uploadMode: "files", // 'files' | 'folder_up'
            newFolderModalOpen: false,
            newDocModalOpen: false,
            newDocType: "word",
            renameModalOpen: false,
            renameFileId: null,
            moveModalOpen: false,
            moveFileId: null,
            shareModalOpen: false,
            sharePermission: "edit",
            shareRecipient: "Pavla Ukázková (pavla.ukazkova@firma-priklad.cz)",
            versionModalOpen: false,
            previewModalOpen: false,
            previewFileId: null,

            contextMenu: { open: false, x: 0, y: 0, fileId: null, variant: "home", openSub: null },

            forYouCards: [
                { id: "c1", fileId: "f_audit_sprava", title: "Digi HRS - audit správa", type: "excel", author: "Petr Vzorový edited this", time: "před 5 h", initials: "PV", avatarBg: "#0078d4", thumb: "sheet_green" },
                { id: "c2", fileId: "f_zadani_nzp", title: "Zadani_scenare_NZP", type: "excel", author: "automatik shared this with you", time: "Včera", initials: "", avatarBg: "#c8c6c4", thumb: "sheet_grid" },
                { id: "c3", fileId: "f_citrix_pdf", title: "CitrixDeco_Portal_spolecnosti", type: "pdf", author: "You recently opened", time: "před 3 h", initials: "", avatarBg: "#e8f2fc", thumb: "pdf_red", systemIcon: "recent" },
                { id: "c4", fileId: "f_m365", title: "Jak ovládám aplikace Microsoft 365", type: "excel", author: "You edited", time: "před 4 h", initials: "", avatarBg: "#e8f2fc", thumb: "sheet_clean", systemIcon: "edit" }
            ],

            libraries: [
                { id: "lib_digi", name: "DIGI HRS", badge: "DH", color: "#d83b01", desc: "Týmové dokumenty, audity a správa školení" },
                { id: "lib_czsk", name: "Česko-Slovensko SPOLU", badge: "CS", color: "#a4262c", desc: "Společné migrační podklady a portál" },
                { id: "lib_hrs", name: "HRS (_int_cz)", badge: "HR", color: "#323130", desc: "Interní směrnice a formuláře" },
                { id: "lib_nzp", name: "Analyza-NZP - Analyza-nzp", badge: "AN", color: "#605e5c", desc: "Analytické podklady a scénáře" },
                { id: "lib_ino", name: "INovační komunita", badge: "IN", color: "#5c2d91", desc: "Nápady, prototypy a sdílené prezentace" },
                { id: "lib_zp", name: "Team Správa ŽP a Digi", badge: "TS", color: "#0078d4", desc: "Projektové výstupy a harmonogramy" },
                { id: "lib_sp", name: "Sprava (_int_cz) - Site Ass...", badge: "SP", color: "#a4262c", desc: "Provozní dokumentace a šablony" },
                { id: "lib_comp", name: "Zaměstnanci - Comp&Ben", badge: "ZB", color: "#c50f1f", desc: "Benefity a informace pro zaměstnance" }
            ],

            files: [
                { id: "f_local_plan", name: "Plan_obce_2026.docx", type: "word", modified: "Dnes 9:12", modifiedSort: 999, owner: "Jana Testovací", size: "96 kB", sizeBytes: 98304, sharing: "Soukromé", activity: "Uloženo pouze lokálně: C:\\Dokumenty\\Plan_obce_2026.docx (není zálohováno)", section: "my_files", lib: "Moje soubory", local: true, parentId: null, favorite: false, offline: false, versions: [
                    { ver: "Verze 1.0 (Lokální verze)", date: "Dnes 09:12", author: "Jana Testovací", size: "96 kB", current: true }
                ]},
                { id: "f_teams_chat", name: "Soubory z chatu aplikace Microsoft Teams", type: "folder", modified: "20.10.2020", modifiedSort: 100, owner: "Jana Testovací", size: "3 položky", sizeBytes: 0, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false },
                { id: "f_chat_1", name: "Poznamky_sprint_12.docx", type: "word", modified: "Před 2 dny", modifiedSort: 400, owner: "Pavla Ukázková", size: "118 kB", sizeBytes: 120832, sharing: "Sdíleno", sharedDir: "with_me", activity: "Sdíleno v chatu · před 2 dny", section: "my_files", lib: "Moje soubory", parentId: "f_teams_chat", favorite: false, versions: [
                    { ver: "Verze 1.0", date: "Před 2 dny", author: "Pavla Ukázková", size: "118 kB", current: true }
                ]},
                { id: "f_chat_2", name: "Export_ucastnici_webinar.xlsx", type: "excel", modified: "Před 5 dny", modifiedSort: 350, owner: "Jana Testovací", size: "54 kB", sizeBytes: 55296, sharing: "Sdíleno", sharedDir: "by_me", activity: "Vy nasdílel(a) tento soubor", section: "my_files", lib: "Moje soubory", parentId: "f_teams_chat", favorite: false, versions: [
                    { ver: "Verze 2.0", date: "Před 5 dny", author: "Jana Testovací", size: "54 kB", current: true },
                    { ver: "Verze 1.0", date: "Před 7 dny", author: "Jana Testovací", size: "48 kB", current: false }
                ]},
                { id: "f_chat_3", name: "Grafika_kampan_jaro.pdf", type: "pdf", modified: "12. 4.", modifiedSort: 250, owner: "Tomáš Ukázka", size: "2,4 MB", sizeBytes: 2516582, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "my_files", lib: "Moje soubory", parentId: "f_teams_chat", favorite: false },
                { id: "f_vystrizky", name: "Aplikace Výstřižky", type: "video", modified: "před 24 min", modifiedSort: 980, owner: "Jana Testovací", size: "4,2 MB", sizeBytes: 4404019, sharing: "Soukromé", activity: "Upravili jste tento dokument. · před 28 min", section: "both", lib: "Moje soubory", parentId: null, favorite: true, editedByYou: true, versions: [
                    { ver: "Verze 2.0", date: "Dnes 14:04", author: "Jana Testovací", size: "4,2 MB", current: true },
                    { ver: "Verze 1.0", date: "Včera 16:22", author: "Jana Testovací", size: "3,9 MB", current: false }
                ]},
                { id: "f_pyramida", name: "pyramida_digitalnich_dovednosti.pdf", type: "pdf", modified: "před 2 min", modifiedSort: 990, owner: "Jana Testovací", size: "1,4 MB", sizeBytes: 1468006, sharing: "Sdíleno", sharedDir: "by_me", activity: "", section: "both", lib: "DIGI HRS", parentId: null, favorite: false },
                { id: "f_m365", name: "Jak ovládám aplikace Microsoft 365.xlsx", type: "excel", modified: "před 4 h", modifiedSort: 860, owner: "Jana Testovací", size: "745 kB", sizeBytes: 762880, sharing: "Sdíleno", sharedDir: "by_me", activity: "Upravili jste tento dokument. · před 4 h", section: "both", lib: "Moje soubory", parentId: null, favorite: true, editedByYou: true, versions: [
                    { ver: "Verze 3.0", date: "Dnes 10:40", author: "Jana Testovací", size: "745 kB", current: true },
                    { ver: "Verze 2.0", date: "Včera 14:15", author: "Petr Vzorový", size: "712 kB", current: false },
                    { ver: "Verze 1.0", date: "15.10.2026 09:10", author: "Jana Testovací", size: "680 kB", current: false }
                ]},
                { id: "f_legacy", name: "legacy.csv", type: "csv", modified: "před 2 h", modifiedSort: 900, owner: "Jana Testovací", size: "13,1 kB", sizeBytes: 13414, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false, versions: [
                    { ver: "Verze 2.0", date: "Dnes 11:20", author: "Jana Testovací", size: "13,1 kB", current: true },
                    { ver: "Verze 1.0 (Původní export)", date: "Včera 17:05", author: "Jana Testovací", size: "12,4 kB", current: false }
                ]},
                { id: "f_dana", name: "priklad_dokument.docx", type: "word", modified: "Včera", modifiedSort: 700, owner: "Jana Testovací", size: "563 kB", sizeBytes: 576512, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false, versions: [
                    { ver: "Verze 1.0", date: "Včera 15:00", author: "Jana Testovací", size: "563 kB", current: true }
                ]},
                { id: "f_souhrn", name: "Souhrn digi učení týmu výstupy 2026.docx", type: "word", modified: "23. 4.", modifiedSort: 600, owner: "Jana Testovací", size: "13,0 kB", sizeBytes: 13312, sharing: "Sdíleno", sharedDir: "by_me", activity: "Vy nasdílel(a) tento soubor. · 23. 4.", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false, sharedByYou: true },
                { id: "f_shortcut_dl", name: "Stažené soubory – zástupce.lnk", type: "shortcut", modified: "10. 4.", modifiedSort: 500, owner: "Jana Testovací", size: "771 B", sizeBytes: 771, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false },
                { id: "f_onenote_klient", name: "Poznámky u klienta – Práce", type: "onenote", modified: "8. 4.", modifiedSort: 480, owner: "Jana Testovací", size: "—", sizeBytes: 0, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false },
                { id: "f_smlouva", name: "Smlouva_priklad_2026 - změna údajů.docx", type: "word", modified: "5. 4.", modifiedSort: 470, owner: "Jana Testovací", size: "604 kB", sizeBytes: 618496, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false },
                { id: "f_poukaz", name: "Pavla_poukaz_ukazka.docx", type: "word", modified: "3. 4.", modifiedSort: 460, owner: "Jana Testovací", size: "2,98 MB", sizeBytes: 3124756, sharing: "Soukromé", activity: "", section: "my_files", lib: "Moje soubory", parentId: null, favorite: false },
                { id: "f_citrix_pdf", name: "CitrixDeco_Portal_spolecnosti.pdf", type: "pdf", modified: "před 3 h", modifiedSort: 890, owner: "Eva Ukázková", size: "2,1 MB", sizeBytes: 2202009, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "Česko-Slovensko SPOLU", parentId: null, favorite: false },
                { id: "f_citrix_xls", name: "Citrix_Deco_Předběžný harmonogram migrace.xlsx", type: "excel", modified: "před 3 h", modifiedSort: 885, owner: "Eva Ukázková", size: "890 kB", sizeBytes: 911360, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "Česko-Slovensko SPOLU", parentId: null, favorite: false },
                { id: "f_koord", name: "Tabulka koordinátorů.xlsx", type: "excel", modified: "před 3 h", modifiedSort: 880, owner: "Eva Ukázková", size: "450 kB", sizeBytes: 460800, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "Česko-Slovensko SPOLU", parentId: null, favorite: false },
                { id: "f_audit_sprava", name: "Digi HRS - audit správa.xlsx", type: "excel", modified: "před 4 h", modifiedSort: 870, owner: "Pavla Ukázková", size: "1,1 MB", sizeBytes: 1153433, sharing: "Sdíleno", sharedDir: "with_me", activity: "Petr Vzorový upravil(a) tento dokument. · před 5 h", section: "both", lib: "DIGI HRS", parentId: null, favorite: false, versions: [
                    { ver: "Verze 4.0", date: "Dnes 09:30", author: "Petr Vzorový", size: "1,1 MB", current: true },
                    { ver: "Verze 3.0", date: "Včera 16:45", author: "Pavla Ukázková", size: "1,0 MB", current: false },
                    { ver: "Verze 2.0", date: "14.10.2026 11:05", author: "Jana Testovací", size: "960 kB", current: false }
                ]},
                { id: "f_audit_m365", name: "AUDIT_HRS_M365.xlsx", type: "excel", modified: "před 4 h", modifiedSort: 865, owner: "Pavla Ukázková", size: "920 kB", sizeBytes: 942080, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "DIGI HRS", parentId: null, favorite: false },
                { id: "f_zadani_nzp", name: "Zadani_scenare_NZP.xlsx", type: "excel", modified: "Včera", modifiedSort: 720, owner: "Tomáš Ukázka", size: "312 kB", sizeBytes: 319488, sharing: "Sdíleno", sharedDir: "with_me", activity: "automatik sdílel(a) tento soubor · Včera", section: "both", lib: "Analyza-NZP - Analyza-nzp", parentId: null, favorite: false },
                { id: "f_ppt_pres", name: "Prezentace_inovace_Q2.pptx", type: "ppt", modified: "před 6 h", modifiedSort: 820, owner: "Lukáš Příklad", size: "3,6 MB", sizeBytes: 3774873, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "INovační komunita", parentId: null, favorite: false },
                { id: "f_hrs_smernice", name: "Interni_smernice_prace_na_dalku.pdf", type: "pdf", modified: "14. 4.", modifiedSort: 550, owner: "Pavla Ukázková", size: "480 kB", sizeBytes: 491520, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "HRS (_int_cz)", parentId: null, favorite: false },
                { id: "f_comp_ben", name: "Prehled_benefitu_2026.pdf", type: "pdf", modified: "01. 4.", modifiedSort: 430, owner: "Eva Ukázková", size: "715 kB", sizeBytes: 732160, sharing: "Sdíleno", sharedDir: "with_me", activity: "", section: "both", lib: "Zaměstnanci - Comp&Ben", parentId: null, favorite: false }
            ],

            trash: [
                { id: "f_trash_1", name: "Stary_navrh_rozpoctu_2024.xlsx", type: "excel", modified: "Před 12 dny", owner: "Jana Testovací", size: "218 kB", deletedAt: "Před 12 dny", lib: "Moje soubory", section: "my_files" }
            ],

            meetings: [
                { id: "mt_1", title: "Týdenní porada DIGI HRS", date: "Dnes 10:00 – 10:45", organizer: "Pavla Ukázková", fileId: "f_audit_sprava", fileName: "Digi HRS - audit správa.xlsx", type: "excel" },
                { id: "mt_2", title: "Migrace Citrix – synchronizace", date: "Včera 14:00 – 15:00", organizer: "Eva Ukázková", fileId: "f_citrix_xls", fileName: "Citrix_Deco_Předběžný harmonogram migrace.xlsx", type: "excel" },
                { id: "mt_3", title: "Inovační sprint Q2 – prezentace", date: "19.10.2026 09:30 – 10:30", organizer: "Lukáš Příklad", fileId: "f_ppt_pres", fileName: "Prezentace_inovace_Q2.pptx", type: "ppt" },
                { id: "mt_4", title: "Workshop Výstřižky a záznamy", date: "17.10.2026 13:00 – 13:45", organizer: "Jana Testovací", fileId: "f_vystrizky", fileName: "Aplikace Výstřižky", type: "video" }
            ]
        };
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

    attachGlobalListeners() {
        this.destroy();
        this._docClickHandler = (e) => {
            const s = this.state;
            if (!s) return;
            if (!e.target.closest?.(".od-context-menu") && !e.target.closest?.("[data-od-dots]") && !e.target.closest?.("#od-cmd-more")) {
                if (s.contextMenu.open) {
                    s.contextMenu.open = false;
                    s.contextMenu.openSub = null;
                    this.rerenderCurrentHost();
                    return;
                }
            }
            if (!e.target.closest?.(".od-create-wrap") && s.createMenuOpen) {
                s.createMenuOpen = false;
                this.rerenderCurrentHost();
                return;
            }
            if (!e.target.closest?.(".od-search-scope-wrap") && s.searchScopeOpen) {
                s.searchScopeOpen = false;
                this.rerenderCurrentHost();
                return;
            }
            if (!e.target.closest?.(".od-apps-popover") && !e.target.closest?.("#od-ol-rail-apps") && s.outlookAppsFlyoutOpen) {
                s.outlookAppsFlyoutOpen = false;
                this.rerenderCurrentHost();
            }
        };
        this._docKeyHandler = (e) => {
            if (e.key !== "Escape") return;
            const s = this.state;
            if (!s) return;
            const hadAny = s.contextMenu.open || s.createMenuOpen || s.searchScopeOpen || s.outlookAppsFlyoutOpen ||
                s.uploadModalOpen || s.shareModalOpen || s.versionModalOpen || s.newFolderModalOpen ||
                s.newDocModalOpen || s.renameModalOpen || s.moveModalOpen || s.previewModalOpen || s.detailsDrawerOpen;
            if (!hadAny) return;
            s.contextMenu.open = false;
            s.contextMenu.openSub = null;
            s.createMenuOpen = false;
            s.searchScopeOpen = false;
            s.outlookAppsFlyoutOpen = false;
            s.uploadModalOpen = false;
            s.shareModalOpen = false;
            s.versionModalOpen = false;
            s.newFolderModalOpen = false;
            s.newDocModalOpen = false;
            s.renameModalOpen = false;
            s.moveModalOpen = false;
            s.previewModalOpen = false;
            s.detailsDrawerOpen = false;
            this.rerenderCurrentHost();
        };
        document.addEventListener("click", this._docClickHandler);
        document.addEventListener("keydown", this._docKeyHandler);
    },

    escapeHtml(str) {
        if (str === null || str === undefined) return "";
        return String(str)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    },

    // ========================================================================
    // FLUENT SVG IKONY (bez emoji)
    // ========================================================================
    fileIcon(type, size = 20) {
        const s = size;
        if (type === "word") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><rect x="6" y="2" width="16" height="20" rx="2" fill="#41a5ee"/><path d="M6 12h16v8a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2z" fill="#185abd"/><path d="M6 7h16v5H6z" fill="#2b7cd3"/><rect x="2" y="6" width="12" height="12" rx="2" fill="#103f91"/><path d="M4.8 9l1.1 6h1.2l.9-3.9L8.9 15h1.2l1.1-6H10l-.6 3.9L8.5 9h-1l-.9 3.9L6 9H4.8z" fill="#fff"/></svg>`;
        }
        if (type === "excel") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><rect x="6" y="2" width="16" height="20" rx="2" fill="#33c481"/><path d="M6 12h16v8a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2z" fill="#107c41"/><path d="M14 2h6a2 2 0 0 1 2 2v8h-8V2z" fill="#21a366"/><rect x="2" y="6" width="12" height="12" rx="2" fill="#185c37"/><path d="M5.2 9h1.5l1.3 2.2L9.3 9h1.5l-2 3 2.1 3H9.3L8 12.7 6.7 15H5.1l2.1-3L5.2 9z" fill="#fff"/></svg>`;
        }
        if (type === "csv") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><rect x="6" y="2" width="16" height="20" rx="2" fill="#f3f2f1" stroke="#c8c6c4" stroke-width="1"/><text x="14.5" y="15" text-anchor="middle" font-size="8.5" font-weight="700" font-family="Segoe UI,sans-serif" fill="#107c41">a,</text><rect x="2" y="6" width="10" height="12" rx="2" fill="#185c37"/><path d="M4.3 9h1.3l1.4 2.2L8.4 9h1.3L7.8 12l2 3H8.4L7 12.7 5.6 15H4.2l2-3-1.9-3z" fill="#fff"/></svg>`;
        }
        if (type === "ppt") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><circle cx="14" cy="12" r="9" fill="#d24726"/><path d="M14 3a9 9 0 0 1 9 9h-9V3z" fill="#f39c73"/><path d="M14 3a9 9 0 0 0-9 9h9V3z" fill="#ed6c47"/><rect x="2" y="6" width="12" height="12" rx="2" fill="#c43e1c"/><path d="M5.5 9h2.7c1.4 0 2.3.8 2.3 2.1s-.9 2.1-2.3 2.1H6.9V15H5.5V9zm1.4 3h1.2c.6 0 1-.3 1-.9s-.4-.9-1-.9H6.9V12z" fill="#fff"/></svg>`;
        }
        if (type === "pdf") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><path d="M6 2h9l5 5v15a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z" fill="#fff" stroke="#d1d1d1" stroke-width="1"/><path d="M15 2v5h5" fill="#f3f2f1" stroke="#d1d1d1" stroke-width="1"/><rect x="5" y="12" width="14" height="6" rx="1" fill="#d13438"/><text x="12" y="16.5" text-anchor="middle" font-size="4.8" font-weight="700" font-family="Segoe UI,sans-serif" fill="#fff">PDF</text></svg>`;
        }
        if (type === "onenote") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><rect x="6" y="2" width="15" height="20" rx="2" fill="#9332bf"/><rect x="19" y="4" width="3" height="4" rx=".5" fill="#ca64ea"/><rect x="19" y="9" width="3" height="4" rx=".5" fill="#ae4bd5"/><rect x="19" y="14" width="3" height="4" rx=".5" fill="#7719aa"/><rect x="2" y="6" width="12" height="12" rx="2" fill="#7719aa"/><path d="M5.2 15V9h1.4l2.7 4V9h1.4v6H9.3l-2.7-4v4H5.2z" fill="#fff"/></svg>`;
        }
        if (type === "video") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><rect x="2" y="4" width="20" height="16" rx="3" fill="#efe9f9" stroke="#d8cbf2" stroke-width="1"/><path d="M3 7a3 3 0 0 1 3-3h12a3 3 0 0 1 3 3v1H3V7z" fill="#8764b8"/><path d="M10 10.5l6 3.5-6 3.5v-7z" fill="#744da8"/></svg>`;
        }
        if (type === "shortcut") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="#f3f2f1" stroke="#8a8886" stroke-width="1.3"/><ellipse cx="12" cy="12" rx="4" ry="9" fill="none" stroke="#8a8886" stroke-width="1.2"/><path d="M3.5 12h17M4.8 8h14.4M4.8 16h14.4" stroke="#8a8886" stroke-width="1"/></svg>`;
        }
        if (type === "folder") {
            return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><path d="M2 6a2 2 0 0 1 2-2h5.2l2 2H20a2 2 0 0 1 2 2v1H2V6z" fill="#e6b800"/><rect x="2" y="8" width="20" height="12" rx="2" fill="#ffcc33"/></svg>`;
        }
        return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-file" aria-hidden="true"><path d="M6 2h9l5 5v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z" fill="#f3f2f1" stroke="#8a8886" stroke-width="1.2"/></svg>`;
    },

    uiIcon(name, size = 16) {
        const s = size;
        const p = {
            home: `<path d="M3 10.5L12 3l9 7.5V20a1 1 0 0 1-1 1h-5.5v-6h-5v6H4a1 1 0 0 1-1-1v-9.5z" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/>`,
            home_filled: `<path d="M3 10.5L12 3l9 7.5V20a1 1 0 0 1-1 1h-5.5v-6h-5v6H4a1 1 0 0 1-1-1v-9.5z" fill="currentColor"/>`,
            folder: `<path d="M3 7a2 2 0 0 1 2-2h4.2l2 2H19a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/>`,
            folder_filled: `<path d="M3 7a2 2 0 0 1 2-2h4.2l2 2H19a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="currentColor"/>`,
            people: `<circle cx="9" cy="8" r="3" fill="none" stroke="currentColor" stroke-width="1.7"/><path d="M3.5 19c0-3 2.5-5 5.5-5s5.5 2 5.5 5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><circle cx="16.5" cy="9" r="2.2" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M16.5 13.5c2.2 0 4 1.5 4 4" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            star: `<path d="M12 3l2.7 5.5 6.1.9-4.4 4.3 1 6.1L12 16.9 6.6 19.8l1-6.1L3.2 9.4l6.1-.9L12 3z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            star_filled: `<path d="M12 3l2.7 5.5 6.1.9-4.4 4.3 1 6.1L12 16.9 6.6 19.8l1-6.1L3.2 9.4l6.1-.9L12 3z" fill="#e5a000" stroke="#e5a000" stroke-width="1"/>`,
            library: `<path d="M4 5h3v14H4zM9 4h3v15H9zM14.5 5.5l2.8-.7 3.2 13.5-2.8.7z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            trash: `<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v6M14 11v6" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`,
            person: `<circle cx="12" cy="8" r="3.5" fill="none" stroke="currentColor" stroke-width="1.7"/><path d="M5 19.5c0-3.3 3.1-5.5 7-5.5s7 2.2 7 5.5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`,
            calendar: `<rect x="3.5" y="5" width="17" height="15.5" rx="2" fill="none" stroke="currentColor" stroke-width="1.7"/><path d="M3.5 9.5h17M8 3.5v3M16 3.5v3" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`,
            media: `<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="none" stroke="currentColor" stroke-width="1.7"/><circle cx="9" cy="10" r="1.7" fill="currentColor"/><path d="M4.5 17l4.5-4.5 3.5 3.5 3-3 4 4" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            search: `<circle cx="10.8" cy="10.8" r="6.2" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M15.5 15.5L20 20" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>`,
            plus: `<path d="M12 5v14M5 12h14" stroke="currentColor" stroke-width="2" stroke-linecap="round"/>`,
            upload: `<path d="M12 16V4m0 0l-4.5 4.5M12 4l4.5 4.5M4 17v2a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-2" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`,
            download: `<path d="M12 4v12m0 0l-4.5-4.5M12 16l4.5-4.5M4 17v2a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-2" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`,
            share: `<path d="M14 5l6 5.5-6 5.5v-3.2c-5 0-8.2 1.8-10 5.7.6-5.2 3.3-9.3 10-10.1V5z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            link: `<path d="M9.5 14.5l5-5M11 7.5l1.5-1.5a3.5 3.5 0 0 1 5 5L16 12.5M13 16.5L11.5 18a3.5 3.5 0 0 1-5-5L8 11.5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`,
            lock_user: `<circle cx="9.5" cy="8" r="3" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M3.5 19c0-2.8 2.6-4.8 6-4.8M15 14.5h5v5h-5v-5zm1.2 0v-1.2a1.3 1.3 0 0 1 2.6 0v1.2" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>`,
            edit: `<path d="M4 20h4l10.5-10.5a2 2 0 0 0-2.8-2.8L5.2 17.2 4 20z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            move: `<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M9 13h6m0 0l-2-2m2 2l-2 2" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>`,
            copy: `<rect x="8.5" y="8.5" width="11" height="12" rx="1.8" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M15.5 8.5V6a1.8 1.8 0 0 0-1.8-1.8H6A1.8 1.8 0 0 0 4.2 6v9.5c0 1 .8 1.8 1.8 1.8h2.5" fill="none" stroke="currentColor" stroke-width="1.6"/>`,
            duplicate: `<rect x="4" y="4" width="12" height="12" rx="1.6" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M8 20h10a2 2 0 0 0 2-2V8M10 8v4m-2-2h4" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            offline: `<circle cx="12" cy="12" r="8.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M8.5 12.2l2.3 2.3 4.8-4.8" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`,
            automate: `<path d="M13 3L5 13h6l-1 8 8-10h-6l1-8z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            history: `<path d="M4.5 12a7.5 7.5 0 1 0 2.2-5.3L4.5 9M4.5 4.5V9H9M12 8v4.2l2.8 1.6" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`,
            info: `<circle cx="12" cy="12" r="8.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12 11v5M12 8h.01" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>`,
            preview: `<path d="M4 9V5h4M16 5h4v4M20 15v4h-4M8 19H4v-4" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/><circle cx="12" cy="12" r="2.2" fill="none" stroke="currentColor" stroke-width="1.5"/>`,
            location: `<path d="M3 8a2 2 0 0 1 2-2h4l1.5 2H19a2 2 0 0 1 2 2v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8z" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12 16l3.5-3.5m0 0H13m2.5 0V15" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/>`,
            shortcut_add: `<rect x="4" y="4" width="16" height="16" rx="2.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M9 15l6-6m0 0h-4.5m4.5 0v4.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`,
            cloud: `<path d="M7.5 18h9.5a4 4 0 0 0 .5-8 5.5 5.5 0 0 0-10.6-1.3A4 4 0 0 0 7.5 18z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            cloud_upload: `<path d="M7.5 18h9.5a4 4 0 0 0 .5-8 5.5 5.5 0 0 0-10.6-1.3A4 4 0 0 0 7.5 18z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/><path d="M12 15.5V10m0 0l-2.2 2.2M12 10l2.2 2.2" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`,
            dots: `<circle cx="5.5" cy="12" r="1.5" fill="currentColor"/><circle cx="12" cy="12" r="1.5" fill="currentColor"/><circle cx="18.5" cy="12" r="1.5" fill="currentColor"/>`,
            close: `<path d="M6 6l12 12M18 6L6 18" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>`,
            chevron_down: `<path d="M6 9.5l6 5.5 6-5.5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>`,
            chevron_right: `<path d="M9.5 6l5.5 6-5.5 6" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>`,
            check: `<path d="M5 12.5l4.2 4.2L19 7" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>`,
            waffle: `<circle cx="6" cy="6" r="1.4" fill="currentColor"/><circle cx="12" cy="6" r="1.4" fill="currentColor"/><circle cx="18" cy="6" r="1.4" fill="currentColor"/><circle cx="6" cy="12" r="1.4" fill="currentColor"/><circle cx="12" cy="12" r="1.4" fill="currentColor"/><circle cx="18" cy="12" r="1.4" fill="currentColor"/><circle cx="6" cy="18" r="1.4" fill="currentColor"/><circle cx="12" cy="18" r="1.4" fill="currentColor"/><circle cx="18" cy="18" r="1.4" fill="currentColor"/>`,
            monitor: `<rect x="3" y="4.5" width="18" height="12" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M8.5 20h7M12 16.5V20" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            settings: `<circle cx="12" cy="12" r="3" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12 3.5l1.3 2.1 2.4-.5.9 2.3 2.3.9-.5 2.4 2.1 1.3-1.4 2 .5 2.4-2.3.9-.9 2.3-2.4-.5-1.3 2.1-1.3-2.1-2.4.5-.9-2.3-2.3-.9.5-2.4-1.4-2 2.1-1.3-.5-2.4 2.3-.9.9-2.3 2.4.5L12 3.5z" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/>`,
            help: `<circle cx="12" cy="12" r="8.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M9.7 9.5a2.4 2.4 0 1 1 3.7 2c-.9.6-1.4 1.1-1.4 2.1M12 16.6h.01" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            bell: `<path d="M6.5 16.5v-5a5.5 5.5 0 0 1 11 0v5l1.5 1.8H5l1.5-1.8zM10 19.5a2 2 0 0 0 4 0" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            mail: `<rect x="3" y="5.5" width="18" height="13" rx="1.8" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M3.5 6.5l8.5 6.2 8.5-6.2" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>`,
            todo: `<path d="M4.5 12.5l4.2 4.2L19.5 6.5" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>`,
            notes: `<rect x="5" y="3.5" width="14" height="17" rx="1.8" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M8.5 8h7M8.5 12h7M8.5 16h4.5" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            apps: `<rect x="4" y="4" width="6.5" height="6.5" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.6"/><rect x="13.5" y="4" width="6.5" height="6.5" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.6"/><rect x="4" y="13.5" width="6.5" height="6.5" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.6"/><rect x="13.5" y="13.5" width="6.5" height="6.5" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.6"/>`,
            filter_lines: `<path d="M4 7h16M7 12h10M10 17h4" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>`,
            recent_eye: `<path d="M4.5 12a7.5 7.5 0 0 1 15 0" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M7.5 12a4.5 4.5 0 0 1 9 0" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><circle cx="12" cy="12.5" r="1.4" fill="currentColor"/>`,
            folder_plus: `<path d="M3 7a2 2 0 0 1 2-2h4.2l2 2H19a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12 10.5v5M9.5 13h5" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>`,
            back: `<path d="M19 12H5m0 0l6-6m-6 6l6 6" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>`,
            forward: `<path d="M5 12h14m0 0l-6-6m6 6l-6 6" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>`,
            refresh: `<path d="M19.5 12a7.5 7.5 0 1 1-2.2-5.3L19.5 9M19.5 4.5V9H15" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`,
            lock: `<rect x="5" y="10.5" width="14" height="9.5" rx="2" fill="none" stroke="currentColor" stroke-width="1.7"/><path d="M8.5 10.5V7.8a3.5 3.5 0 0 1 7 0v2.7" fill="none" stroke="currentColor" stroke-width="1.7"/>`,
            restore: `<path d="M4.5 12a7.5 7.5 0 1 0 2.2-5.3L4.5 9M4.5 4.5V9H9" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`,
            list_view: `<path d="M4 6h16M4 12h16M4 18h16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`,
            reading_pane: `<rect x="3.5" y="5" width="17" height="14" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12.5 5v14" stroke="currentColor" stroke-width="1.6"/>`,
            win_logo: `<rect x="3" y="3" width="8" height="8" rx="1" fill="#00adef"/><rect x="13" y="3" width="8" height="8" rx="1" fill="#00adef"/><rect x="3" y="13" width="8" height="8" rx="1" fill="#00adef"/><rect x="13" y="13" width="8" height="8" rx="1" fill="#00adef"/>`,
            teams_brand: `<rect x="2" y="4" width="20" height="16" rx="4" fill="#5059c9"/><rect x="5" y="7" width="8" height="10" rx="1.5" fill="#464eb8"/><path d="M6.8 9.6h4.4v1.1H9.6v3.7H8.4v-3.7H6.8V9.6z" fill="#fff"/><circle cx="16.5" cy="9.2" r="1.9" fill="#fff"/><path d="M13.8 14.5c0-1.6 1.2-2.6 2.7-2.6s2.7 1 2.7 2.6" fill="#fff" opacity=".85"/>`,
            outlook_brand: `<rect x="9" y="5" width="12.5" height="14" rx="1.5" fill="#28a8ea"/><path d="M9 7l6.2 4.5L21.5 7" fill="none" stroke="#fff" stroke-width="1.3"/><rect x="2.5" y="6.5" width="10.5" height="11" rx="1.8" fill="#0364b8"/><circle cx="7.8" cy="12" r="2.7" fill="none" stroke="#fff" stroke-width="1.5"/>`,
            chrome_brand: `<circle cx="12" cy="12" r="9.5" fill="#fff"/><path d="M12 2.5A9.5 9.5 0 0 1 20.2 7.2H12a4.8 4.8 0 0 0-4.1 2.4L4.7 4.1A9.4 9.4 0 0 1 12 2.5z" fill="#ea4335"/><path d="M20.2 7.2A9.5 9.5 0 0 1 11.4 21.5l3.6-6.2A4.8 4.8 0 0 0 16.8 12c0-1.8-1-3.4-2.5-4.2l5.9-.6z" fill="#fbbc04"/><path d="M11.4 21.5A9.5 9.5 0 0 1 4.7 4.1l3.6 6.2a4.8 4.8 0 0 0 3.7 6.5l-.6 4.7z" fill="#34a853"/><circle cx="12" cy="12" r="4.1" fill="#4285f4" stroke="#fff" stroke-width="1.4"/>`,
            onedrive_brand: `<path d="M7 16.5h10.5a3.5 3.5 0 0 0 .5-7A5 5 0 0 0 8.2 8.2 3.8 3.8 0 0 0 7 16.5z" fill="#28a8ea"/><path d="M7 16.5h10.5a3.5 3.5 0 0 0 1.3-.3L12.5 11l-5.5 5.5z" fill="#0078d4" opacity=".55"/>`
        };
        return `<svg width="${s}" height="${s}" viewBox="0 0 24 24" class="od-svg-ui" aria-hidden="true">${p[name] || p.info}</svg>`;
    },

    cardThumbSvg(kind) {
        if (kind === "pdf_red") {
            return `<div class="od-fy-thumb od-thumb-red"><div class="od-tr-title">SPOLEČNOSTI</div><div class="od-tr-line"></div><div class="od-tr-line short"></div><div class="od-tr-btn">Portál společnosti</div></div>`;
        }
        if (kind === "sheet_green") {
            return `<div class="od-fy-thumb od-thumb-sheet"><div class="od-ts-row hdr green"></div><div class="od-ts-row"><span class="g"></span><span></span><span></span></div><div class="od-ts-row"><span class="g"></span><span class="g2"></span><span></span></div><div class="od-ts-row"><span class="g"></span><span></span><span class="g2"></span></div><div class="od-ts-row"><span class="g"></span><span></span><span></span></div><div class="od-ts-row"><span class="g"></span><span class="g2"></span><span></span></div></div>`;
        }
        if (kind === "sheet_grid") {
            return `<div class="od-fy-thumb od-thumb-sheet"><div class="od-ts-row hdr grey"></div><div class="od-ts-row"><span></span><span class="a"></span><span></span></div><div class="od-ts-row"><span></span><span></span><span class="y"></span></div><div class="od-ts-row"><span class="b"></span><span></span><span></span></div><div class="od-ts-row"><span></span><span class="g2"></span><span class="y"></span></div><div class="od-ts-row"><span></span><span></span><span></span></div></div>`;
        }
        return `<div class="od-fy-thumb od-thumb-sheet"><div class="od-ts-row hdr blue"></div><div class="od-ts-row"><span></span><span></span><span></span></div><div class="od-ts-row"><span></span><span></span><span></span></div><div class="od-ts-row"><span></span><span></span><span></span></div><div class="od-ts-row"><span></span><span></span><span></span></div></div>`;
    },

    // ========================================================================
    // RENDEROVÁNÍ HLAVNÍHO RÁMU (Desktop / Chrome / Outlook)
    // ========================================================================
    render() {
        const s = this.state;

        if (s.environment === "teams" && window.SandboxModules.teams) {
            if (!window.SandboxModules.teams.state) {
                window.SandboxModules.teams.init(this.container, this.mission, this.callbacks);
            }
            window.SandboxModules.teams.container = this.container;
            window.SandboxModules.teams.callbacks = this.callbacks;
            window.SandboxModules.teams.state.launchedFromDesktop = true;
            window.SandboxModules.teams.render();
            return;
        }

        this.container.innerHTML = `
            <div class="od-win11-desktop" id="od-root">
                <div class="od-win11-bloom"></div>
                ${s.environment === "desktop" ? this.renderWin11DesktopContent() : this.renderActiveEnvironmentWindow()}
                ${this.renderOverlays()}
                ${this.renderWin11Taskbar()}
            </div>
        `;

        this.bindEvents();
    },

    // Voláno přímo z teams.js
    renderEmbeddedOneDrive(hostType) {
        const s = this.state;
        const env = hostType || s.environment || "teams";
        return `
            <div class="od-main-layout od-host-${this.escapeHtml(env)}" id="od-embedded-root">
                ${this.renderOneDriveInnerLayout(env)}
                ${this.renderOverlays()}
            </div>
        `;
    },

    renderOverlays() {
        const s = this.state;
        return `
            ${s.contextMenu.open ? this.renderContextMenu() : ""}
            ${s.uploadModalOpen ? this.renderUploadModal() : ""}
            ${s.newFolderModalOpen ? this.renderNewFolderModal() : ""}
            ${s.newDocModalOpen ? this.renderNewDocModal() : ""}
            ${s.renameModalOpen ? this.renderRenameModal() : ""}
            ${s.moveModalOpen ? this.renderMoveModal() : ""}
            ${s.shareModalOpen ? this.renderShareModal() : ""}
            ${s.versionModalOpen ? this.renderVersionModal() : ""}
            ${s.previewModalOpen ? this.renderPreviewModal() : ""}
        `;
    },

    renderWin11DesktopContent() {
        return `
            <div class="od-desktop-icons">
                <div class="od-desk-icon" data-launch-env="teams">
                    <div class="od-desk-icon-badge" style="background:#464eb8;">${this.uiIcon("teams_brand", 30)}</div>
                    <span>Microsoft Teams</span>
                </div>
                <div class="od-desk-icon" data-launch-env="outlook">
                    <div class="od-desk-icon-badge" style="background:#0078d4;">${this.uiIcon("outlook_brand", 30)}</div>
                    <span>Microsoft Outlook</span>
                </div>
                <div class="od-desk-icon" data-launch-env="chrome">
                    <div class="od-desk-icon-badge" style="background:#ffffff;">${this.uiIcon("chrome_brand", 30)}</div>
                    <span>Google Chrome</span>
                </div>
            </div>

            <div class="od-launcher-card">
                <div class="od-launcher-eyebrow">Plocha Windows 11 • Rozcestník OneDrive</div>
                <h2>Kudy chceš OneDrive otevřít?</h2>
                <p>Vyber si, zda chceš OneDrive spustit přes <strong>Microsoft Teams</strong>, <strong>Microsoft Outlook</strong> nebo <strong>Google Chrome</strong>:</p>
                <div class="od-launcher-grid">
                    <div class="od-launcher-tile" data-launch-env="teams">
                        <div class="od-desk-icon-badge" style="background:#464eb8;">${this.uiIcon("teams_brand", 28)}</div>
                        <strong>Microsoft Teams</strong>
                        <small>Otevře Teams → vlevo klikni na <b>OneDrive</b> nebo na <b>•••</b></small>
                    </div>
                    <div class="od-launcher-tile" data-launch-env="outlook">
                        <div class="od-desk-icon-badge" style="background:#0078d4;">${this.uiIcon("outlook_brand", 28)}</div>
                        <strong>Microsoft Outlook</strong>
                        <small>Otevře Outlook → vlevo klikni na <b>Aplikace → OneDrive</b></small>
                    </div>
                    <div class="od-launcher-tile" data-launch-env="chrome">
                        <div class="od-desk-icon-badge" style="background:#ffffff;">${this.uiIcon("chrome_brand", 28)}</div>
                        <strong>Google Chrome</strong>
                        <small>Otevře webový prohlížeč s adresou OneDrive</small>
                    </div>
                </div>
            </div>
        `;
    },

    renderWin11Taskbar() {
        const s = this.state;
        return `
            <footer class="od-win11-taskbar">
                <div class="od-tb-weather" data-launch-env="desktop">
                    <span class="od-tb-sun"></span>
                    <span>16 °C Jasno</span>
                </div>
                <div class="od-taskbar-center">
                    <div class="od-tb-icon ${s.environment === "desktop" ? "active" : ""}" data-launch-env="desktop" title="Plocha Windows 11">${this.uiIcon("win_logo", 20)}</div>
                    <div class="od-tb-icon ${s.environment === "teams" ? "active" : ""}" data-launch-env="teams" title="Microsoft Teams">${this.uiIcon("teams_brand", 22)}</div>
                    <div class="od-tb-icon ${s.environment === "outlook" ? "active" : ""}" data-launch-env="outlook" title="Microsoft Outlook">${this.uiIcon("outlook_brand", 22)}</div>
                    <div class="od-tb-icon ${s.environment === "chrome" ? "active" : ""}" data-launch-env="chrome" title="Google Chrome">${this.uiIcon("chrome_brand", 21)}</div>
                </div>
                <div class="od-taskbar-tray">
                    <span>${this.uiIcon("cloud", 14)}</span>
                    <span>CES</span>
                    <div class="od-tray-clock">
                        <div>14:32</div>
                        <div class="od-tray-date">21.10.2026</div>
                    </div>
                </div>
            </footer>
        `;
    },

    getScopeLabel() {
        const s = this.state;
        if (s.searchScope === "my_files" || (s.searchScope === "all" && s.activeSection === "my_files" && !s.currentFolderId)) {
            return s.searchScope === "my_files" ? "Moje soubory" : (s.activeSection === "my_files" ? "Moje soubory" : "Všechny soubory");
        }
        if (s.searchScope === "current_folder") return "Aktuální složka";
        return "Všechny soubory";
    },

    renderSearchBar() {
        const s = this.state;
        const scopeLabel = this.getScopeLabel();
        return `
            <div class="od-search-pill">
                <span class="od-search-ico">${this.uiIcon("search", 15)}</span>
                <input type="text" id="od-top-search-input" value="${this.escapeHtml(s.searchQuery)}" placeholder="Hledat">
                <div class="od-search-scope-wrap">
                    <button type="button" class="od-search-scope" id="od-top-search-btn" aria-haspopup="listbox">
                        <span>${this.escapeHtml(scopeLabel)}</span>
                        ${this.uiIcon("chevron_down", 13)}
                    </button>
                    ${s.searchScopeOpen ? `
                        <div class="od-scope-dropdown" role="listbox">
                            <div class="od-scope-item ${s.searchScope === "all" ? "active" : ""}" data-od-scope="all">Všechny soubory</div>
                            <div class="od-scope-item ${s.searchScope === "my_files" ? "active" : ""}" data-od-scope="my_files">Moje soubory</div>
                            <div class="od-scope-item ${s.searchScope === "current_folder" ? "active" : ""}" data-od-scope="current_folder">Aktuální složka</div>
                        </div>
                    ` : ""}
                </div>
            </div>
        `;
    },

    renderActiveEnvironmentWindow() {
        const s = this.state;

        if (s.environment === "chrome") {
            const pageTitle = s.activeSection === "my_files" ? "Moje soubory - OneDrive" : "Domů - OneDrive";
            return `
                <div class="od-app-window">
                    <div class="od-chrome-tabs">
                        <div class="od-chrome-tab">
                            ${this.uiIcon("onedrive_brand", 15)}
                            <span>${pageTitle}</span>
                            <span class="od-chrome-tab-x" data-launch-env="desktop" title="Zavřít">${this.uiIcon("close", 12)}</span>
                        </div>
                        <span class="od-chrome-tab-plus">+</span>
                        <button type="button" class="od-chrome-back-desk" data-launch-env="desktop">${this.uiIcon("win_logo", 12)} Plocha</button>
                    </div>
                    <div class="od-chrome-navbar">
                        <span class="od-chrome-nav-btns">${this.uiIcon("back", 15)}${this.uiIcon("forward", 15)}${this.uiIcon("refresh", 14)}</span>
                        <div class="od-chrome-url">
                            ${this.uiIcon("lock", 12)}
                            <span>firma-priklad-my.sharepoint.com/?login_hint=jana.testovaci%40firma-priklad.cz&amp;source=waffle</span>
                        </div>
                        <span class="od-chrome-nav-btns">${this.uiIcon("star", 14)}${this.uiIcon("person", 14)}${this.uiIcon("dots", 15)}</span>
                    </div>
                    <div class="od-chrome-bookmarks">
                        <span class="od-bm-item">${this.uiIcon("apps", 12)} Aplikace</span>
                        <span class="od-bm-item">Office</span>
                        <span class="od-bm-item">Digitální archiv</span>
                        <span class="od-bm-item">HRS</span>
                        <span class="od-bm-item">Šablony</span>
                        <span class="od-bm-item">Nástroje</span>
                    </div>
                    <div class="od-web-header">
                        <div class="od-web-brand">
                            <span class="od-web-hdr-icon" title="Spouštěč aplikací">${this.uiIcon("waffle", 18)}</span>
                            <span class="od-web-brand-text">OneDrive</span>
                        </div>
                        ${this.renderSearchBar()}
                        <div class="od-web-actions">
                            <span class="od-web-hdr-icon" title="Synchronizace počítače">${this.uiIcon("monitor", 17)}</span>
                            <span class="od-web-hdr-icon" title="Nastavení">${this.uiIcon("settings", 17)}</span>
                            <span class="od-web-hdr-icon" title="Nápověda">${this.uiIcon("help", 17)}</span>
                            <div class="od-web-avatar" title="Jana Testovací">JT</div>
                        </div>
                    </div>
                    <div class="od-main-layout od-host-chrome">
                        ${this.renderOneDriveInnerLayout("chrome")}
                    </div>
                </div>
            `;
        }

        // OUTLOOK HOST (onedrive_outlook.png)
        const totalItems = s.files.length;
        return `
            <div class="od-app-window">
                <div class="od-outlook-header">
                    <div class="od-ol-hdr-left">
                        <span class="od-ol-ico-btn" title="Outlook">${this.uiIcon("outlook_brand", 18)}</span>
                        <span class="od-ol-ico-btn" title="Obnovit">${this.uiIcon("refresh", 14)}</span>
                        <span class="od-ol-ico-btn" title="Zpět">${this.uiIcon("back", 14)}</span>
                    </div>
                    <div class="od-ol-search">
                        ${this.uiIcon("search", 14)}
                        <input type="text" id="od-top-search-input" value="${this.escapeHtml(s.searchQuery)}" placeholder="Hledat">
                    </div>
                    <div class="od-ol-hdr-right">
                        <div class="od-ol-avatar" title="Jana Testovací">JT</div>
                        <span class="od-ol-ico-btn" title="Oznámení">${this.uiIcon("bell", 15)}</span>
                        <button type="button" class="od-ol-desk-btn" data-launch-env="desktop">Plocha</button>
                    </div>
                </div>
                <div class="od-outlook-subbar">
                    <div class="od-ol-sub-left">
                        <span class="od-ol-menu-txt">Soubor</span>
                        <span class="od-ol-menu-txt">Nápověda</span>
                    </div>
                    <div class="od-ol-sub-right">
                        <label class="od-ol-toggle-wrap" id="od-ol-new-toggle">
                            <span>Vyzkoušejte nový Outlook</span>
                            <span class="od-ol-toggle ${s.outlookNewToggle ? "on" : ""}"><span class="od-ol-toggle-knob"></span></span>
                        </label>
                        <button type="button" class="od-ol-copilot-btn">Copilot ${this.uiIcon("chevron_down", 12)}</button>
                    </div>
                </div>
                <div class="od-main-layout od-host-outlook">
                    <aside class="od-host-rail">
                        <div class="od-host-rail-btn" title="Pošta">${this.uiIcon("mail", 18)}</div>
                        <div class="od-host-rail-btn" title="Kalendář">${this.uiIcon("calendar", 18)}</div>
                        <div class="od-host-rail-btn" title="Lidé">${this.uiIcon("people", 18)}</div>
                        <div class="od-host-rail-btn" title="To Do">${this.uiIcon("todo", 18)}</div>
                        <div class="od-host-rail-btn" title="Poznámky">${this.uiIcon("notes", 18)}</div>
                        <div class="od-host-rail-btn ${s.outlookOneDriveLoaded || !s.outlookAppsFlyoutOpen ? "active" : ""}" id="od-ol-rail-cloud" title="OneDrive">${this.uiIcon("onedrive_brand", 19)}</div>
                        <div class="od-host-rail-btn ${s.outlookAppsFlyoutOpen ? "active" : ""}" id="od-ol-rail-apps" title="Další aplikace">${this.uiIcon("apps", 18)}</div>
                    </aside>

                    ${s.outlookAppsFlyoutOpen ? `
                        <div class="od-apps-popover" onclick="event.stopPropagation()">
                            <div class="od-apps-grid">
                                <div class="od-app-tile" data-ol-app="groups"><span class="od-at-ico" style="background:#e6f2fc;color:#0078d4;">${this.uiIcon("people", 20)}</span><span>Groups</span></div>
                                <div class="od-app-tile" data-ol-app="loop"><span class="od-at-ico" style="background:#efe6fc;color:#6264a7;">L</span><span>Loop</span></div>
                                <div class="od-app-tile" data-ol-app="viva"><span class="od-at-ico" style="background:#e0f2fe;color:#0284c7;">VE</span><span>Viva Engage</span></div>
                                <div class="od-app-tile" data-ol-app="bookings"><span class="od-at-ico" style="background:#e0f2f1;color:#038387;">B</span><span>Bookings</span></div>
                                <div class="od-app-tile highlight" id="od-ol-pick-onedrive"><span class="od-at-ico" style="background:#eff6fc;">${this.uiIcon("onedrive_brand", 22)}</span><span>OneDrive</span></div>
                                <div class="od-app-tile" data-ol-app="powerbi"><span class="od-at-ico" style="background:#fef9c3;color:#a16207;">BI</span><span>Power BI</span></div>
                                <div class="od-app-tile" data-ol-app="planner"><span class="od-at-ico" style="background:#dcfce7;color:#15803d;">P</span><span>Planner</span></div>
                                <div class="od-app-tile" data-ol-app="org"><span class="od-at-ico" style="background:#f3f2f1;color:#323130;">OE</span><span>Org Explorer</span></div>
                            </div>
                            <div class="od-apps-footer">
                                <button type="button" class="od-apps-footer-link" data-ol-footer="options">Možnosti</button>
                                <button type="button" class="od-apps-footer-link" data-ol-footer="add">Přidat aplikace</button>
                            </div>
                        </div>
                    ` : ""}

                    ${this.renderOneDriveInnerLayout("outlook")}
                </div>
                <footer class="od-outlook-statusbar">
                    <div class="od-ol-sb-left">
                        <span>Položky: ${totalItems}</span>
                        <span>Nepřečteno: 3</span>
                    </div>
                    <div class="od-ol-sb-right">
                        <span>Všechny složky jsou aktuální.</span>
                        <span>Připojený přes poskytovatele: Microsoft Exchange</span>
                        <span class="od-ol-sb-ico">${this.uiIcon("list_view", 12)}</span>
                        <span class="od-ol-sb-ico">${this.uiIcon("reading_pane", 12)}</span>
                        <span class="od-ol-zoom">− <span class="od-ol-zoom-track"><span class="od-ol-zoom-knob"></span></span> + &nbsp;100 %</span>
                    </div>
                </footer>
            </div>
        `;
    },

    // ========================================================================
    // FILTROVÁNÍ, ŘAZENÍ A ZÍSKÁNÍ VIDITELNÝCH SOUBORŮ
    // ========================================================================
    getFilteredFiles() {
        const s = this.state;
        const q = (s.searchQuery || "").trim().toLowerCase();
        const nf = (s.nameFilterQuery || "").trim().toLowerCase();

        let list = s.files.filter(f => {
            if (s.activeSection === "my_files") {
                if (f.section !== "my_files" && f.section !== "both") return false;
                if ((f.parentId || null) !== (s.currentFolderId || null)) {
                    // When searching inside current folder or my files, allow matching
                    if (!q && !nf) return false;
                    if (s.searchScope === "current_folder" && (f.parentId || null) !== (s.currentFolderId || null)) return false;
                }
            } else if (s.activeSection === "library" && s.activeLibraryName) {
                if (f.lib !== s.activeLibraryName) return false;
            } else if (s.activeSection === "shared") {
                if (f.sharing !== "Sdíleno") return false;
                if (s.sharedSubTab === "with_me" && f.sharedDir === "by_me") return false;
                if (s.sharedSubTab === "by_me" && f.sharedDir !== "by_me") return false;
            } else if (s.activeSection === "favorites") {
                if (!f.favorite) return false;
            } else if (s.activeSection === "people") {
                if (s.activePersonFilter && f.owner !== s.activePersonFilter) return false;
            } else if (s.activeSection === "media") {
                if (!["video", "pdf", "ppt"].includes(f.type)) return false;
            } else if (s.activeSection === "home") {
                if (f.parentId) return false;
            }

            if (s.searchScope === "my_files" && q && f.section !== "my_files" && f.section !== "both") return false;
            if (s.searchScope === "current_folder" && q && s.activeSection === "my_files" && (f.parentId || null) !== (s.currentFolderId || null)) return false;

            if (s.typeFilter !== "all") {
                if (s.typeFilter === "excel" && f.type !== "excel" && f.type !== "csv") return false;
                else if (s.typeFilter !== "excel" && f.type !== s.typeFilter) return false;
            }
            if (q && !f.name.toLowerCase().includes(q) && !f.owner.toLowerCase().includes(q) && !f.lib.toLowerCase().includes(q)) return false;
            if (nf && !f.name.toLowerCase().includes(nf) && !f.owner.toLowerCase().includes(nf)) return false;
            return true;
        });

        // Folders first in my_files
        list.sort((a, b) => {
            if (s.activeSection === "my_files") {
                const aF = a.type === "folder" ? 0 : 1;
                const bF = b.type === "folder" ? 0 : 1;
                if (aF !== bF) return aF - bF;
            }
            const mul = s.sortDir === "asc" ? 1 : -1;
            if (s.sortBy === "name") return a.name.localeCompare(b.name, "cs") * mul;
            if (s.sortBy === "owner") return a.owner.localeCompare(b.owner, "cs") * mul;
            if (s.sortBy === "size") return ((a.sizeBytes || 0) - (b.sizeBytes || 0)) * mul;
            if (s.sortBy === "sharing") return (a.sharing || "").localeCompare(b.sharing || "", "cs") * mul;
            return ((a.modifiedSort || 0) - (b.modifiedSort || 0)) * mul;
        });

        return list;
    },

    // ========================================================================
    // VNITŘNÍ ROZVRŽENÍ ONEDRIVE (Sdílené pro Chrome, Teams i Outlook)
    // ========================================================================
    renderOneDriveInnerLayout(hostType) {
        const s = this.state;
        const selectedFile = s.files.find(f => f.id === s.selectedFileId) || null;
        const visibleFiles = this.getFilteredFiles();

        return `
            <aside class="od-left-sidebar">
                ${hostType === "teams" ? `
                    <div class="od-sidebar-host-title">
                        <span>OneDrive</span>
                        ${this.uiIcon("monitor", 16)}
                    </div>
                ` : ""}

                <div class="od-create-wrap">
                    <button type="button" class="od-btn-create" id="od-btn-create-upload">
                        ${this.uiIcon("plus", 15)}
                        <span>Vytvořit nebo nahrát</span>
                    </button>
                    ${s.createMenuOpen ? `
                        <div class="od-create-menu" onclick="event.stopPropagation()">
                            <div class="od-ctx-item" data-od-create="folder"><span class="od-ctx-item-left">${this.fileIcon("folder", 16)}<span>Složka</span></span></div>
                            <div class="od-ctx-sep"></div>
                            <div class="od-ctx-item" data-od-create="files"><span class="od-ctx-item-left">${this.uiIcon("upload", 15)}<span><strong>Nahrát soubory</strong></span></span></div>
                            <div class="od-ctx-item" data-od-create="folder_up"><span class="od-ctx-item-left">${this.uiIcon("folder_plus", 15)}<span>Nahrát složku</span></span></div>
                            <div class="od-ctx-sep"></div>
                            <div class="od-ctx-item" data-od-create="word"><span class="od-ctx-item-left">${this.fileIcon("word", 16)}<span>Dokument Word</span></span></div>
                            <div class="od-ctx-item" data-od-create="excel"><span class="od-ctx-item-left">${this.fileIcon("excel", 16)}<span>Sešit Excel</span></span></div>
                            <div class="od-ctx-item" data-od-create="ppt"><span class="od-ctx-item-left">${this.fileIcon("ppt", 16)}<span>Prezentace PowerPoint</span></span></div>
                        </div>
                    ` : ""}
                </div>

                <div class="od-account-label">Jana Testovací</div>

                <div class="od-nav-link ${s.activeSection === "home" ? "active" : ""}" data-od-nav="home">${this.uiIcon(s.activeSection === "home" ? "home_filled" : "home", 16)}<span>Domů</span></div>
                <div class="od-nav-link ${s.activeSection === "my_files" ? "active" : ""}" data-od-nav="my_files">${this.uiIcon(s.activeSection === "my_files" ? "folder_filled" : "folder", 16)}<span>Moje soubory</span></div>
                <div class="od-nav-link ${s.activeSection === "shared" ? "active" : ""}" data-od-nav="shared">${this.uiIcon("people", 16)}<span>Sdílené</span></div>
                <div class="od-nav-link ${s.activeSection === "favorites" ? "active" : ""}" data-od-nav="favorites">${this.uiIcon("star", 16)}<span>Oblíbené</span></div>
                <div class="od-nav-link ${s.activeSection === "libraries_overview" ? "active" : ""}" data-od-nav="libraries_overview">${this.uiIcon("library", 16)}<span>Knihovny</span></div>
                <div class="od-nav-link ${s.activeSection === "trash" ? "active" : ""}" data-od-nav="trash">${this.uiIcon("trash", 16)}<span>Koš</span>${s.trash.length ? `<span class="od-nav-count">${s.trash.length}</span>` : ""}</div>

                <div class="od-nav-section-title">Procházet soubory podle</div>
                <div class="od-nav-link ${s.activeSection === "people" ? "active" : ""}" data-od-nav="people">${this.uiIcon("person", 16)}<span>Lidé</span></div>
                <div class="od-nav-link ${s.activeSection === "meetings" ? "active" : ""}" data-od-nav="meetings">${this.uiIcon("calendar", 16)}<span>Schůzky</span></div>
                <div class="od-nav-link ${s.activeSection === "media" ? "active" : ""}" data-od-nav="media">${this.uiIcon("media", 16)}<span>Multimédia</span></div>

                <div class="od-nav-section-title">Rychlý přístup</div>
                ${s.libraries.map(lib => `
                    <div class="od-nav-link ${s.activeSection === "library" && s.activeLibraryName === lib.name ? "active" : ""}" data-od-lib="${this.escapeHtml(lib.name)}" title="${this.escapeHtml(lib.name)}">
                        <span class="od-lib-badge" style="background:${lib.color}">${this.escapeHtml(lib.badge)}</span>
                        <span class="od-nav-text">${this.escapeHtml(lib.name)}</span>
                    </div>
                `).join("")}

                <div class="od-storage-box">
                    <div class="od-storage-title">Úložiště</div>
                    <div class="od-storage-bar"><div class="od-storage-bar-fill" style="width:22%;"></div></div>
                    <div class="od-storage-meta">214,3 GB použito z 1 TB</div>
                </div>
            </aside>

            <main class="od-content-area">
                ${this.renderMainSectionContent(hostType, selectedFile, visibleFiles)}
            </main>

            ${s.detailsDrawerOpen && selectedFile ? this.renderDetailsDrawer(selectedFile) : ""}
        `;
    },

    renderMainSectionContent(hostType, selectedFile, visibleFiles) {
        const s = this.state;

        if (s.activeSection === "libraries_overview") {
            return this.renderLibrariesOverview();
        }
        if (s.activeSection === "trash") {
            return this.renderTrashView();
        }
        if (s.activeSection === "meetings") {
            return this.renderMeetingsView();
        }
        if (s.activeSection === "media") {
            return this.renderMediaView(visibleFiles);
        }

        const isMyFiles = s.activeSection === "my_files";
        const isHome = s.activeSection === "home";
        const currentFolder = s.currentFolderId ? s.files.find(f => f.id === s.currentFolderId) : null;

        let html = "";

        if (isHome) {
            const cards = hostType === "teams" || hostType === "outlook" ? s.forYouCards.slice(0, 3) : s.forYouCards;
            html += `
                <h3 class="od-section-heading">Pro vás</h3>
                <div class="od-for-you-grid ${cards.length === 3 ? "cols-3" : "cols-4"}">
                    ${cards.map(c => `
                        <div class="od-for-you-card">
                            <div class="od-fy-top">
                                ${this.fileIcon(c.type, 18)}
                                <span class="od-fy-title" title="${this.escapeHtml(c.title)}">${this.escapeHtml(c.title)}</span>
                            </div>
                            <div class="od-fy-body">
                                <div class="od-fy-left">
                                    <div class="od-fy-meta">
                                        <span class="od-fy-avatar" style="background:${c.avatarBg};">
                                            ${c.systemIcon === "recent" ? this.uiIcon("recent_eye", 14) : c.systemIcon === "edit" ? this.uiIcon("edit", 13) : c.initials ? this.escapeHtml(c.initials) : this.uiIcon("person", 14)}
                                        </span>
                                        <div class="od-fy-author">
                                            <span>${this.escapeHtml(c.author)}</span>
                                            <small>${this.escapeHtml(c.time)}</small>
                                        </div>
                                    </div>
                                    <button type="button" class="od-card-open-btn" data-od-open-card="${this.escapeHtml(c.fileId)}">Otevřít</button>
                                </div>
                                ${this.cardThumbSvg(c.thumb)}
                            </div>
                        </div>
                    `).join("")}
                </div>
            `;
        } else if (isMyFiles) {
            html += `
                <div class="od-page-header">
                    <div class="od-breadcrumb">
                        ${currentFolder ? `
                            <span class="od-bc-link" id="od-bc-root">Moje soubory</span>
                            <span class="od-bc-sep">${this.uiIcon("chevron_right", 14)}</span>
                            <span class="od-bc-current">${this.escapeHtml(currentFolder.name)}</span>
                        ` : `
                            <h2 class="od-page-title">Moje soubory ${this.uiIcon("chevron_down", 15)}</h2>
                        `}
                    </div>
                </div>
            `;
        } else if (s.activeSection === "shared") {
            html += `
                <div class="od-page-header">
                    <h2 class="od-page-title">Sdílené</h2>
                    <div class="od-subtabs">
                        <button type="button" class="od-subtab ${s.sharedSubTab === "with_me" ? "active" : ""}" data-od-shared-tab="with_me">Sdíleno s vámi</button>
                        <button type="button" class="od-subtab ${s.sharedSubTab === "by_me" ? "active" : ""}" data-od-shared-tab="by_me">Sdíleno vámi</button>
                    </div>
                </div>
            `;
        } else if (s.activeSection === "favorites") {
            html += `<div class="od-page-header"><h2 class="od-page-title">Oblíbené</h2></div>`;
        } else if (s.activeSection === "library") {
            const libObj = s.libraries.find(l => l.name === s.activeLibraryName);
            html += `
                <div class="od-page-header">
                    <div class="od-lib-header-row">
                        <span class="od-lib-badge lg" style="background:${libObj ? libObj.color : "#0078d4"}">${this.escapeHtml(libObj ? libObj.badge : "SP")}</span>
                        <div>
                            <h2 class="od-page-title">${this.escapeHtml(s.activeLibraryName || "Knihovna")}</h2>
                            <div class="od-page-sub">${this.escapeHtml(libObj ? libObj.desc : "Sdílená týmová knihovna SharePoint")}</div>
                        </div>
                    </div>
                </div>
            `;
        } else if (s.activeSection === "people") {
            const owners = Array.from(new Set(s.files.map(f => f.owner)));
            html += `
                <div class="od-page-header"><h2 class="od-page-title">Lidé</h2></div>
                <div class="od-people-grid">
                    <button type="button" class="od-person-card ${!s.activePersonFilter ? "active" : ""}" data-od-person="">
                        <span class="od-person-av all">${this.uiIcon("people", 16)}</span>
                        <span>Všichni</span>
                    </button>
                    ${owners.map(o => {
                        const initials = o.split(" ").map(x => x[0]).join("").slice(0, 2).toUpperCase();
                        return `
                            <button type="button" class="od-person-card ${s.activePersonFilter === o ? "active" : ""}" data-od-person="${this.escapeHtml(o)}">
                                <span class="od-person-av">${this.escapeHtml(initials)}</span>
                                <span>${this.escapeHtml(o)}</span>
                            </button>
                        `;
                    }).join("")}
                </div>
            `;
        }

        // Contextual Command Bar (viditelná když je vybrán soubor)
        if (selectedFile) {
            const isFolder = selectedFile.type === "folder";
            html += `
                <div class="od-command-bar od-cmd-bar">
                    <div class="od-cmd-left">
                        <button type="button" class="od-cmd-btn" id="od-cmd-open">${this.fileIcon(selectedFile.type, 15)} <strong>Otevřít</strong> ${this.uiIcon("chevron_down", 12)}</button>
                        ${isHome || hostType === "teams" ? `<button type="button" class="od-cmd-btn" id="od-cmd-location">${this.uiIcon("location", 15)}<span>Otevřít umístění</span></button>` : ""}
                        <button type="button" class="od-cmd-btn" id="od-cmd-share">${this.uiIcon("share", 15)}<span>Sdílet</span></button>
                        <button type="button" class="od-cmd-btn" id="od-cmd-copy-link">${this.uiIcon("link", 15)}<span>Kopírovat odkaz</span></button>
                        ${isMyFiles ? `<button type="button" class="od-cmd-btn" id="od-cmd-delete">${this.uiIcon("trash", 15)}<span>Odstranit</span></button>` : ""}
                        <button type="button" class="od-cmd-btn" id="od-cmd-favorite">${this.uiIcon(selectedFile.favorite ? "star_filled" : "star", 15)}<span>${selectedFile.favorite ? "V oblíbených" : "Přidat do oblíbených"}</span></button>
                        <button type="button" class="od-cmd-btn" id="od-cmd-shortcut">${this.uiIcon("shortcut_add", 15)}<span>Přidat zástupce</span> ${this.uiIcon("chevron_down", 12)}</button>
                        ${!isFolder ? `<button type="button" class="od-cmd-btn" id="od-cmd-versions">${this.uiIcon("history", 15)}<span>Historie verzí</span></button>` : ""}
                        ${isMyFiles ? `<button type="button" class="od-cmd-btn" id="od-cmd-download">${this.uiIcon("download", 15)}<span>Stáhnout</span></button>` : ""}
                        ${selectedFile.local ? `<button type="button" class="od-cmd-btn primary-cloud" id="od-cmd-cloud">${this.uiIcon("cloud_upload", 15)}<span>Uložit do OneDrive (cloud)</span></button>` : ""}
                        <button type="button" class="od-cmd-btn" id="od-cmd-more" title="Další akce">${this.uiIcon("dots", 15)}</button>
                    </div>
                    <div class="od-cmd-right">
                        <button type="button" class="od-selected-count" id="od-clear-selection" title="Zrušit výběr">${this.uiIcon("close", 12)} <span>Počet vybraných položek: 1</span></button>
                        <button type="button" class="od-cmd-btn ${s.detailsDrawerOpen ? "active" : ""}" id="od-cmd-details">${this.uiIcon("info", 15)}<span>Podrobnosti</span></button>
                    </div>
                </div>
            `;
        }

        // Filtrační pilulky (pouze na Domů: Web = kruhové bez textu, Outlook = s popisky + Další)
        if (isHome) {
            const isLabeled = hostType === "outlook";
            html += `
                <div class="od-type-pills ${isLabeled ? "labeled" : "icon-only-bar"}">
                    <div class="od-pills-group">
                        <span class="od-recent-label">Poslední</span>
                        ${isLabeled ? `
                            <button type="button" class="od-pill-btn ${s.typeFilter === "all" ? "active" : ""}" data-od-type="all">Vše</button>
                            <button type="button" class="od-pill-btn ${s.typeFilter === "word" ? "active" : ""}" data-od-type="word">${this.fileIcon("word", 15)}<span>Word</span></button>
                            <button type="button" class="od-pill-btn ${s.typeFilter === "excel" ? "active" : ""}" data-od-type="excel">${this.fileIcon("excel", 15)}<span>Excel</span></button>
                            <button type="button" class="od-pill-btn ${s.typeFilter === "ppt" ? "active" : ""}" data-od-type="ppt">${this.fileIcon("ppt", 15)}<span>PowerPoint</span></button>
                            <button type="button" class="od-pill-btn ${s.typeFilter === "pdf" ? "active" : ""}" data-od-type="pdf">${this.fileIcon("pdf", 15)}<span>PDF</span></button>
                            <button type="button" class="od-pill-btn" id="od-pill-more">${this.uiIcon("filter_lines", 13)}<span>Další</span></button>
                        ` : `
                            <button type="button" class="od-pill-btn icon-only ${s.typeFilter === "all" ? "active" : ""}" data-od-type="all" title="Vše">${this.uiIcon("filter_lines", 14)}</button>
                            <button type="button" class="od-pill-btn icon-only ${s.typeFilter === "word" ? "active" : ""}" data-od-type="word" title="Word">${this.fileIcon("word", 16)}</button>
                            <button type="button" class="od-pill-btn icon-only ${s.typeFilter === "excel" ? "active" : ""}" data-od-type="excel" title="Excel">${this.fileIcon("excel", 16)}</button>
                            <button type="button" class="od-pill-btn icon-only ${s.typeFilter === "ppt" ? "active" : ""}" data-od-type="ppt" title="PowerPoint">${this.fileIcon("ppt", 16)}</button>
                            <button type="button" class="od-pill-btn icon-only ${s.typeFilter === "pdf" ? "active" : ""}" data-od-type="pdf" title="PDF">${this.fileIcon("pdf", 16)}</button>
                        `}
                    </div>
                    <div>
                        <input type="text" class="od-filter-input" id="od-filter-name-inp" value="${this.escapeHtml(s.nameFilterQuery)}" placeholder="Filtrovat podle jména nebo os...">
                    </div>
                </div>
            `;
        }

        // Tabulka souborů
        const sortMark = (col) => s.sortBy === col ? (s.sortDir === "asc" ? " ↑" : " ↓") : "";
        html += `
            <div class="od-table-wrap">
                <table class="od-files-table">
                    <thead>
                        <tr>
                            <th class="od-col-check"></th>
                            <th class="od-th-sort" data-od-sort="name">Název${sortMark("name")} ${this.uiIcon("chevron_down", 12)}</th>
                            <th class="od-th-sort" data-od-sort="modified">${isMyFiles ? "Změněno" : "Otevřené"}${sortMark("modified")} ${this.uiIcon("chevron_down", 12)}</th>
                            <th class="od-th-sort" data-od-sort="owner">${isMyFiles ? "Autor změny" : "Vlastník"}${sortMark("owner")} ${this.uiIcon("chevron_down", 12)}</th>
                            ${isMyFiles ? `<th class="od-th-sort" data-od-sort="size">Velikost${sortMark("size")}</th><th class="od-th-sort" data-od-sort="sharing">Sdílení${sortMark("sharing")}</th>` : ""}
                            <th>Aktivita</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${visibleFiles.length ? visibleFiles.map(f => `
                            <tr class="od-file-row ${s.selectedFileId === f.id ? "selected" : ""}" data-od-file="${this.escapeHtml(f.id)}">
                                <td class="od-col-check"><span class="od-row-check">${this.uiIcon("check", 11)}</span></td>
                                <td>
                                    <div class="od-file-cell-main">
                                        <div class="od-file-name-wrap">
                                            ${this.fileIcon(f.type, 20)}
                                            <div class="od-file-titles">
                                                <div class="od-file-name-line">
                                                    <span class="od-file-name">${this.escapeHtml(f.name)}</span>
                                                    ${f.local ? `<span class="od-local-badge" title="Soubor je uložen pouze na disku C:\\Dokumenty">Lokální soubor (C:\\Dokumenty)</span>` : ""}
                                                    ${f.offline ? `<span class="od-offline-dot" title="Dostupné offline">${this.uiIcon("offline", 13)}</span>` : ""}
                                                </div>
                                                ${!isMyFiles ? `<div class="od-file-sub">${this.escapeHtml(f.lib)}</div>` : ""}
                                            </div>
                                        </div>
                                        <div class="od-hover-actions">
                                            <button type="button" class="od-inline-act" data-od-dots="${this.escapeHtml(f.id)}" title="Další akce (•••)">${this.uiIcon("dots", 15)}</button>
                                            <button type="button" class="od-inline-act" data-od-quick-share="${this.escapeHtml(f.id)}" title="Sdílet odkaz">${this.uiIcon("share", 14)}</button>
                                            <button type="button" class="od-inline-act ${f.favorite ? "starred" : ""}" data-od-quick-fav="${this.escapeHtml(f.id)}" title="${f.favorite ? "Odebrat z oblíbených" : "Přidat do oblíbených"}">${this.uiIcon(f.favorite ? "star_filled" : "star", 14)}</button>
                                        </div>
                                    </div>
                                </td>
                                <td class="od-td-muted">${this.escapeHtml(f.modified)}</td>
                                <td class="od-td-muted">${this.escapeHtml(f.owner)}</td>
                                ${isMyFiles ? `
                                    <td class="od-td-muted">${this.escapeHtml(f.size)}</td>
                                    <td class="od-td-muted">${f.sharing === "Sdíleno" ? `<span class="od-sharing-shared">${this.uiIcon("people", 13)} Sdíleno</span>` : "Soukromé"}</td>
                                ` : ""}
                                <td class="od-activity-cell">
                                    ${f.activity ? `
                                        <span class="od-act-ico">${f.editedByYou || f.activity.includes("upravil") || f.activity.includes("Upravili") ? this.uiIcon("edit", 13) : f.sharedByYou ? this.uiIcon("share", 13) : ""}</span>
                                        <span>${this.escapeHtml(f.activity)}</span>
                                    ` : ""}
                                </td>
                            </tr>
                        `).join("") : `
                            <tr>
                                <td colspan="${isMyFiles ? 7 : 5}" class="od-empty-state">
                                    ${s.activeSection === "favorites" ? "Zatím nemáš žádné oblíbené položky. Klikni na hvězdičku u libovolného souboru." : "Žádné soubory neodpovídají zadanému filtru."}
                                </td>
                            </tr>
                        `}
                    </tbody>
                </table>
            </div>
        `;
        return html;
    },

    renderLibrariesOverview() {
        const s = this.state;
        return `
            <div class="od-page-header">
                <h2 class="od-page-title">Sdílené knihovny SharePoint</h2>
                <div class="od-page-sub">Týmové a projektové knihovny dokumentů dostupné v celé organizaci</div>
            </div>
            <div class="od-lib-cards-grid">
                ${s.libraries.map(lib => {
                    const count = s.files.filter(f => f.lib === lib.name).length;
                    return `
                        <div class="od-lib-card" data-od-lib="${this.escapeHtml(lib.name)}">
                            <div class="od-lib-card-top">
                                <span class="od-lib-badge lg" style="background:${lib.color}">${this.escapeHtml(lib.badge)}</span>
                                <span class="od-lib-count">${count} ${count === 1 ? "soubor" : count < 5 ? "soubory" : "souborů"}</span>
                            </div>
                            <div class="od-lib-card-name">${this.escapeHtml(lib.name)}</div>
                            <div class="od-lib-card-desc">${this.escapeHtml(lib.desc)}</div>
                            <button type="button" class="od-card-open-btn">Otevřít knihovnu</button>
                        </div>
                    `;
                }).join("")}
            </div>
        `;
    },

    renderTrashView() {
        const s = this.state;
        return `
            <div class="od-page-header od-trash-header">
                <div>
                    <h2 class="od-page-title">Koš</h2>
                    <div class="od-page-sub">Odstraněné položky lze obnovit do původního umístění</div>
                </div>
                ${s.trash.length ? `<button type="button" class="od-card-open-btn danger" id="od-empty-trash">${this.uiIcon("trash", 14)} Vyprázdnit koš</button>` : ""}
            </div>
            <div class="od-table-wrap">
                <table class="od-files-table">
                    <thead>
                        <tr><th>Název</th><th>Odstraněno</th><th>Původní umístění</th><th>Velikost</th><th>Akce</th></tr>
                    </thead>
                    <tbody>
                        ${s.trash.length ? s.trash.map(t => `
                            <tr class="od-file-row">
                                <td><div class="od-file-name-wrap">${this.fileIcon(t.type, 18)}<span class="od-file-name">${this.escapeHtml(t.name)}</span></div></td>
                                <td class="od-td-muted">${this.escapeHtml(t.deletedAt || t.modified)}</td>
                                <td class="od-td-muted">${this.escapeHtml(t.lib || "Moje soubory")}</td>
                                <td class="od-td-muted">${this.escapeHtml(t.size)}</td>
                                <td><button type="button" class="od-card-open-btn" data-od-restore-trash="${this.escapeHtml(t.id)}">${this.uiIcon("restore", 13)} Obnovit</button></td>
                            </tr>
                        `).join("") : `<tr><td colspan="5" class="od-empty-state">Koš je prázdný.</td></tr>`}
                    </tbody>
                </table>
            </div>
        `;
    },

    renderMeetingsView() {
        const s = this.state;
        return `
            <div class="od-page-header">
                <h2 class="od-page-title">Schůzky</h2>
                <div class="od-page-sub">Záznamy a dokumenty sdílené během vašich schůzek</div>
            </div>
            <div class="od-table-wrap">
                <table class="od-files-table">
                    <thead><tr><th>Schůzka</th><th>Termín</th><th>Organizátor</th><th>Soubor</th></tr></thead>
                    <tbody>
                        ${s.meetings.map(m => `
                            <tr class="od-file-row" data-od-open-card="${this.escapeHtml(m.fileId)}">
                                <td><strong>${this.escapeHtml(m.title)}</strong></td>
                                <td class="od-td-muted">${this.escapeHtml(m.date)}</td>
                                <td class="od-td-muted">${this.escapeHtml(m.organizer)}</td>
                                <td><div class="od-file-name-wrap">${this.fileIcon(m.type, 18)}<span>${this.escapeHtml(m.fileName)}</span></div></td>
                            </tr>
                        `).join("")}
                    </tbody>
                </table>
            </div>
        `;
    },

    renderMediaView(visibleFiles) {
        return `
            <div class="od-page-header">
                <h2 class="od-page-title">Multimédia</h2>
                <div class="od-page-sub">Videa, záznamy obrazovky, PDF dokumenty a prezentace</div>
            </div>
            <div class="od-media-grid">
                ${visibleFiles.length ? visibleFiles.map(f => `
                    <div class="od-media-card" data-od-open-card="${this.escapeHtml(f.id)}">
                        <div class="od-media-thumb ${f.type === "pdf" ? "red" : f.type === "video" ? "purple" : "orange"}">
                            ${this.fileIcon(f.type, 34)}
                        </div>
                        <div class="od-media-info">
                            <div class="od-media-name">${this.escapeHtml(f.name)}</div>
                            <div class="od-media-meta">${this.escapeHtml(f.modified)} • ${this.escapeHtml(f.size)}</div>
                        </div>
                    </div>
                `).join("") : `<div class="od-empty-state">Žádná multimédia nebyla nalezena.</div>`}
            </div>
        `;
    },

    renderDetailsDrawer(file) {
        return `
            <aside class="od-details-drawer" onclick="event.stopPropagation()">
                <div class="od-drawer-header">
                    <div class="od-drawer-title">${this.fileIcon(file.type, 20)}<span>${this.escapeHtml(file.name)}</span></div>
                    <button type="button" class="od-modal-close" id="od-close-drawer" title="Zavřít">${this.uiIcon("close", 15)}</button>
                </div>
                <div class="od-drawer-preview">
                    ${this.cardThumbSvg(file.type === "pdf" ? "pdf_red" : file.type === "excel" || file.type === "csv" ? "sheet_green" : "sheet_clean")}
                </div>
                ${file.local ? `<div class="od-local-alert"><strong>Lokální soubor</strong><br>Uloženo pouze v C:\\Dokumenty. Pro bezpečné zálohování ulož soubor do OneDrive (cloud).</div>` : ""}
                <div class="od-drawer-meta">
                    <div class="od-drawer-row"><span>Typ</span><strong>${this.escapeHtml(file.type.toUpperCase())}</strong></div>
                    <div class="od-drawer-row"><span>Umístění</span><strong>${this.escapeHtml(file.lib)}</strong></div>
                    <div class="od-drawer-row"><span>Velikost</span><strong>${this.escapeHtml(file.size)}</strong></div>
                    <div class="od-drawer-row"><span>Změněno</span><strong>${this.escapeHtml(file.modified)}</strong></div>
                    <div class="od-drawer-row"><span>Vlastník</span><strong>${this.escapeHtml(file.owner)}</strong></div>
                    <div class="od-drawer-row"><span>Sdílení</span><strong>${this.escapeHtml(file.sharing)}</strong></div>
                    <div class="od-drawer-row"><span>Oblíbené</span><strong>${file.favorite ? "Ano" : "Ne"}</strong></div>
                </div>
                <div class="od-drawer-actions">
                    ${file.local ? `<button type="button" class="od-btn-create full" id="od-drawer-cloud">${this.uiIcon("cloud_upload", 15)} Uložit do OneDrive (cloud)</button>` : ""}
                    <button type="button" class="od-card-open-btn full" id="od-drawer-share">${this.uiIcon("share", 14)} Sdílet odkaz</button>
                    ${file.type !== "folder" ? `<button type="button" class="od-card-open-btn full" id="od-drawer-versions">${this.uiIcon("history", 14)} Historie verzí</button>` : ""}
                </div>
            </aside>
        `;
    },

    // ========================================================================
    // KONTEXTOVÉ MENU (17 položek v Moje soubory, 9 položek na Domů/Teams)
    // ========================================================================
    renderContextMenu() {
        const cm = this.state.contextMenu;
        const file = this.state.files.find(f => f.id === cm.fileId);
        if (!file) return "";
        const isFolder = file.type === "folder";
        const isMyFilesMenu = cm.variant === "my_files";
        const favLabel = file.favorite ? "Odebrat z oblíbených" : "Přidat do oblíbených";

        const subOpen = cm.openSub === "open" ? `
            <div class="od-ctx-sub">
                <div class="od-ctx-item" data-od-ctx="open_web"><span>Otevřít v prohlížeči</span></div>
                <div class="od-ctx-item" data-od-ctx="open_app"><span>Otevřít v aplikaci</span></div>
            </div>` : "";
        const subShortcut = cm.openSub === "shortcut" ? `
            <div class="od-ctx-sub">
                <div class="od-ctx-item" data-od-ctx="shortcut_my"><span>Přidat do Moje soubory</span></div>
                <div class="od-ctx-item" data-od-ctx="shortcut_lib"><span>Připnout do Rychlého přístupu</span></div>
            </div>` : "";
        const subAuto = cm.openSub === "automate" ? `
            <div class="od-ctx-sub">
                <div class="od-ctx-item" data-od-ctx="auto_flow"><span>Power Automate</span></div>
                <div class="od-ctx-item" data-od-ctx="auto_rule"><span>Vytvořit pravidlo</span></div>
            </div>` : "";

        const cloudItem = file.local ? `<div class="od-ctx-item cloud-action" data-od-ctx="cloud_save"><span class="od-ctx-item-left">${this.uiIcon("cloud_upload", 15)}<span><strong>Uložit do OneDrive (cloud)</strong></span></span></div>` : "";

        if (isMyFilesMenu) {
            // Přesných 17 položek ve 4 skupinách podle onedrive_prave_mysitko.png (+ cloud item jen pro lokální soubor)
            return `
                <div class="od-context-menu" style="left:${cm.x}px; top:${cm.y}px;" onclick="event.stopPropagation()">
                    ${cloudItem}
                    ${cloudItem ? `<div class="od-ctx-sep"></div>` : ""}
                    <div class="od-ctx-item has-sub" data-od-sub="open" data-od-ctx="open"><span class="od-ctx-item-left">${this.fileIcon(file.type, 16)}<span>Otevřít</span></span>${this.uiIcon("chevron_right", 13)}${subOpen}</div>
                    <div class="od-ctx-item" data-od-ctx="preview"><span class="od-ctx-item-left">${this.uiIcon("preview", 15)}<span>Náhled</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="share"><span class="od-ctx-item-left">${this.uiIcon("share", 15)}<span>Sdílet</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="copy_link"><span class="od-ctx-item-left">${this.uiIcon("link", 15)}<span>Kopírovat odkaz</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="manage_access"><span class="od-ctx-item-left">${this.uiIcon("lock_user", 15)}<span>Spravovat přístup</span></span></div>
                    <div class="od-ctx-sep"></div>
                    <div class="od-ctx-item" data-od-ctx="delete"><span class="od-ctx-item-left">${this.uiIcon("trash", 15)}<span>Odstranit</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="favorite"><span class="od-ctx-item-left">${this.uiIcon(file.favorite ? "star_filled" : "star", 15)}<span>${favLabel}</span></span></div>
                    <div class="od-ctx-item has-sub" data-od-sub="shortcut" data-od-ctx="shortcut"><span class="od-ctx-item-left">${this.uiIcon("shortcut_add", 15)}<span>Přidat zástupce</span></span>${this.uiIcon("chevron_right", 13)}${subShortcut}</div>
                    <div class="od-ctx-item" data-od-ctx="download"><span class="od-ctx-item-left">${this.uiIcon("download", 15)}<span>Stáhnout</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="rename"><span class="od-ctx-item-left">${this.uiIcon("edit", 15)}<span>Přejmenovat</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="move"><span class="od-ctx-item-left">${this.uiIcon("move", 15)}<span>Přesunout do</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="copy"><span class="od-ctx-item-left">${this.uiIcon("copy", 15)}<span>Kopírovat do</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="duplicate"><span class="od-ctx-item-left">${this.uiIcon("duplicate", 15)}<span>Duplikovat</span></span></div>
                    <div class="od-ctx-item" data-od-ctx="offline"><span class="od-ctx-item-left">${this.uiIcon("offline", 15)}<span>Zpřístupnit v offline režimu</span></span></div>
                    <div class="od-ctx-sep"></div>
                    <div class="od-ctx-item has-sub" data-od-sub="automate" data-od-ctx="automate"><span class="od-ctx-item-left">${this.uiIcon("automate", 15)}<span>Automatizovat</span></span>${this.uiIcon("chevron_right", 13)}${subAuto}</div>
                    ${!isFolder ? `<div class="od-ctx-item" data-od-ctx="versions"><span class="od-ctx-item-left">${this.uiIcon("history", 15)}<span>Historie verzí</span></span></div>` : `<div class="od-ctx-item is-disabled"><span class="od-ctx-item-left">${this.uiIcon("history", 15)}<span>Historie verzí</span></span></div>`}
                    <div class="od-ctx-sep"></div>
                    <div class="od-ctx-item" data-od-ctx="details"><span class="od-ctx-item-left">${this.uiIcon("info", 15)}<span>Podrobnosti</span></span></div>
                </div>
            `;
        }

        // Domů / Teams: 9 položek podle onedrive_teams.png (+ Historie verzí pokud soubor podporuje, + cloud item pokud lokální)
        return `
            <div class="od-context-menu" style="left:${cm.x}px; top:${cm.y}px;" onclick="event.stopPropagation()">
                ${cloudItem}
                ${cloudItem ? `<div class="od-ctx-sep"></div>` : ""}
                <div class="od-ctx-item has-sub" data-od-sub="open" data-od-ctx="open"><span class="od-ctx-item-left">${this.fileIcon(file.type, 16)}<span>Otevřít</span></span>${this.uiIcon("chevron_right", 13)}${subOpen}</div>
                <div class="od-ctx-item" data-od-ctx="open_location"><span class="od-ctx-item-left">${this.uiIcon("location", 15)}<span>Otevřít umístění</span></span></div>
                <div class="od-ctx-item" data-od-ctx="share"><span class="od-ctx-item-left">${this.uiIcon("share", 15)}<span>Sdílet</span></span></div>
                <div class="od-ctx-item" data-od-ctx="copy_link"><span class="od-ctx-item-left">${this.uiIcon("link", 15)}<span>Kopírovat odkaz</span></span></div>
                <div class="od-ctx-item" data-od-ctx="favorite"><span class="od-ctx-item-left">${this.uiIcon(file.favorite ? "star_filled" : "star", 15)}<span>${favLabel}</span></span></div>
                <div class="od-ctx-item has-sub" data-od-sub="shortcut" data-od-ctx="shortcut"><span class="od-ctx-item-left">${this.uiIcon("shortcut_add", 15)}<span>Přidat zástupce</span></span>${this.uiIcon("chevron_right", 13)}${subShortcut}</div>
                <div class="od-ctx-item" data-od-ctx="rename"><span class="od-ctx-item-left">${this.uiIcon("edit", 15)}<span>Přejmenovat</span></span></div>
                <div class="od-ctx-item" data-od-ctx="move"><span class="od-ctx-item-left">${this.uiIcon("move", 15)}<span>Přesunout do</span></span></div>
                <div class="od-ctx-item" data-od-ctx="copy"><span class="od-ctx-item-left">${this.uiIcon("copy", 15)}<span>Kopírovat do</span></span></div>
                ${!isFolder ? `<div class="od-ctx-sep"></div><div class="od-ctx-item" data-od-ctx="versions"><span class="od-ctx-item-left">${this.uiIcon("history", 15)}<span>Historie verzí</span></span></div>` : ""}
            </div>
        `;
    },

    // ========================================================================
    // MODÁLY
    // ========================================================================
    renderUploadModal() {
        const isFolderUp = this.state.uploadMode === "folder_up";
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.uiIcon("upload", 17)} ${isFolderUp ? "Nahrát složku na OneDrive" : "Uložit / Nahrát soubor na OneDrive"}</h3>
                        <button type="button" class="od-modal-close" id="od-close-upload">${this.uiIcon("close", 15)}</button>
                    </div>
                    <p class="od-modal-desc">Vyber pracovní ${isFolderUp ? "složku" : "dokument"} ze svého počítače pro uložení do cloudu OneDrive:</p>
                    <div class="od-upload-list">
                        ${isFolderUp ? `
                            <div class="od-upload-option" data-od-confirm-upload-folder="Projekt_Q3_podklady">
                                ${this.fileIcon("folder", 22)}
                                <div><strong>Projekt_Q3_podklady</strong><div class="od-modal-sub">Složka • 4 dokumenty</div></div>
                            </div>
                        ` : `
                            <div class="od-upload-option recommended" data-od-confirm-upload="Rozpocet_projektu_2026.xlsx">
                                ${this.fileIcon("excel", 22)}
                                <div><strong>Rozpocet_projektu_2026.xlsx</strong><div class="od-modal-sub">Pracovní tabulka • 420 kB</div></div>
                            </div>
                            <div class="od-upload-option" data-od-confirm-upload="Prezentace_strategicke_cile.pptx">
                                ${this.fileIcon("ppt", 22)}
                                <div><strong>Prezentace_strategicke_cile.pptx</strong><div class="od-modal-sub">Prezentace • 1,8 MB</div></div>
                            </div>
                            <div class="od-upload-option" data-od-confirm-upload="Plan_obce_2026.docx">
                                ${this.fileIcon("word", 22)}
                                <div><strong>Plan_obce_2026.docx</strong><div class="od-modal-sub">Lokální soubor (C:\\Dokumenty) • 96 kB</div></div>
                            </div>
                        `}
                    </div>
                    <div class="od-modal-footer"><button type="button" class="od-card-open-btn" id="od-close-upload-btn">Zrušit</button></div>
                </div>
            </div>
        `;
    },

    renderNewFolderModal() {
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.fileIcon("folder", 18)} Nová složka</h3>
                        <button type="button" class="od-modal-close" id="od-close-new-folder">${this.uiIcon("close", 15)}</button>
                    </div>
                    <label class="od-modal-label">Název složky:</label>
                    <input type="text" class="od-modal-input" id="od-new-folder-name" value="Nová složka" placeholder="Zadej název složky">
                    <div class="od-modal-footer">
                        <button type="button" class="od-card-open-btn" id="od-cancel-new-folder">Zrušit</button>
                        <button type="button" class="od-btn-create inline" id="od-confirm-new-folder">Vytvořit</button>
                    </div>
                </div>
            </div>
        `;
    },

    renderNewDocModal() {
        const t = this.state.newDocType;
        const labels = { word: "Dokument Word", excel: "Sešit Excel", ppt: "Prezentace PowerPoint" };
        const exts = { word: ".docx", excel: ".xlsx", ppt: ".pptx" };
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.fileIcon(t, 18)} Nový: ${labels[t] || "Dokument"}</h3>
                        <button type="button" class="od-modal-close" id="od-close-new-doc">${this.uiIcon("close", 15)}</button>
                    </div>
                    <p class="od-modal-desc">Dokument se uloží přímo do cloudu OneDrive (vždy aktuální a zálohovaný).</p>
                    <label class="od-modal-label">Název dokumentu:</label>
                    <input type="text" class="od-modal-input" id="od-new-doc-name" value="Dokument_2026${exts[t] || ".docx"}">
                    <div class="od-modal-footer">
                        <button type="button" class="od-card-open-btn" id="od-cancel-new-doc">Zrušit</button>
                        <button type="button" class="od-btn-create inline" id="od-confirm-new-doc">Vytvořit na OneDrive</button>
                    </div>
                </div>
            </div>
        `;
    },

    renderRenameModal() {
        const f = this.state.files.find(x => x.id === this.state.renameFileId);
        if (!f) return "";
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.uiIcon("edit", 16)} Přejmenovat</h3>
                        <button type="button" class="od-modal-close" id="od-close-rename">${this.uiIcon("close", 15)}</button>
                    </div>
                    <label class="od-modal-label">Nový název:</label>
                    <input type="text" class="od-modal-input" id="od-rename-input" value="${this.escapeHtml(f.name)}">
                    <div class="od-modal-footer">
                        <button type="button" class="od-card-open-btn" id="od-cancel-rename">Zrušit</button>
                        <button type="button" class="od-btn-create inline" id="od-confirm-rename">Uložit</button>
                    </div>
                </div>
            </div>
        `;
    },

    renderMoveModal() {
        const s = this.state;
        const f = s.files.find(x => x.id === s.moveFileId);
        if (!f) return "";
        const folders = s.files.filter(x => x.type === "folder" && x.id !== f.id);
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.uiIcon("move", 16)} Přesunout „${this.escapeHtml(f.name)}“</h3>
                        <button type="button" class="od-modal-close" id="od-close-move">${this.uiIcon("close", 15)}</button>
                    </div>
                    <div class="od-move-list">
                        <div class="od-move-option" data-od-move-target="root:Moje soubory">${this.fileIcon("folder", 18)}<span>Moje soubory (kořen)</span></div>
                        ${folders.map(fo => `<div class="od-move-option" data-od-move-target="folder:${this.escapeHtml(fo.id)}">${this.fileIcon("folder", 18)}<span>${this.escapeHtml(fo.name)}</span></div>`).join("")}
                        ${s.libraries.slice(0, 4).map(l => `<div class="od-move-option" data-od-move-target="lib:${this.escapeHtml(l.name)}"><span class="od-lib-badge" style="background:${l.color}">${this.escapeHtml(l.badge)}</span><span>${this.escapeHtml(l.name)}</span></div>`).join("")}
                    </div>
                    <div class="od-modal-footer"><button type="button" class="od-card-open-btn" id="od-cancel-move">Zrušit</button></div>
                </div>
            </div>
        `;
    },

    renderShareModal() {
        const s = this.state;
        const file = s.files.find(f => f.id === s.selectedFileId) || s.files[0];
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.uiIcon("share", 16)} Sdílet „${this.escapeHtml(file ? file.name : "soubor")}“</h3>
                        <button type="button" class="od-modal-close" id="od-close-share">${this.uiIcon("close", 15)}</button>
                    </div>
                    <p class="od-modal-desc">Sdílením odkazu na OneDrive pracují všichni nad jedním originálem a <strong>nevznikají duplicity</strong>.</p>
                    <label class="od-modal-label">Příjemce:</label>
                    <input type="text" class="od-modal-input" id="od-share-recipient" value="${this.escapeHtml(s.shareRecipient)}" placeholder="Pavla Ukázková (pavla.ukazkova@firma-priklad.cz)">
                    <label class="od-modal-label">Oprávnění odkazu:</label>
                    <select class="od-modal-select" id="od-share-perm-select">
                        <option value="edit" ${s.sharePermission === "edit" ? "selected" : ""}>Lidé ve vaší organizaci můžou upravovat</option>
                        <option value="view" ${s.sharePermission === "view" ? "selected" : ""}>Lidé ve vaší organizaci můžou jen zobrazit (Čtení)</option>
                    </select>
                    <div class="od-modal-footer space">
                        <button type="button" class="od-card-open-btn" id="od-confirm-copy-link">${this.uiIcon("link", 14)} Kopírovat odkaz</button>
                        <button type="button" class="od-btn-create inline" id="od-confirm-send-share">Poslat odkaz</button>
                    </div>
                </div>
            </div>
        `;
    },

    renderVersionModal() {
        const s = this.state;
        const file = s.files.find(f => f.id === s.selectedFileId);
        if (!file || file.type === "folder") return "";
        const versions = file.versions || [
            { ver: "Verze 2.0", date: "Dnes 11:20", author: "Jana Testovací", size: file.size || "13,1 kB", current: true },
            { ver: "Verze 1.0 (Původní verze)", date: "Včera 17:05", author: "Jana Testovací", size: "12,4 kB", current: false }
        ];
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box">
                    <div class="od-modal-header">
                        <h3>${this.uiIcon("history", 17)} Historie verzí – ${this.escapeHtml(file.name)}</h3>
                        <button type="button" class="od-modal-close" id="od-close-versions">${this.uiIcon("close", 15)}</button>
                    </div>
                    <div class="od-version-list">
                        ${versions.map((v, idx) => `
                            <div class="od-version-item ${idx === 0 ? "is-current" : ""}">
                                <div>
                                    <div class="od-ver-name">${this.escapeHtml(v.ver)}${idx === 0 ? ` <span class="od-ver-pill">Aktuální</span>` : ""}</div>
                                    <div class="od-modal-sub">${this.escapeHtml(v.date)} • ${this.escapeHtml(v.author)} • ${this.escapeHtml(v.size)}</div>
                                </div>
                                ${idx > 0 ? `<button type="button" class="od-card-open-btn accent" data-od-restore-ver="${idx}">↺ Obnovit verzi</button>` : ""}
                            </div>
                        `).join("")}
                    </div>
                    <div class="od-modal-footer"><button type="button" class="od-card-open-btn" id="od-close-versions2">Zavřít</button></div>
                </div>
            </div>
        `;
    },

    renderPreviewModal() {
        const f = this.state.files.find(x => x.id === this.state.previewFileId);
        if (!f) return "";
        return `
            <div class="od-modal-backdrop">
                <div class="od-modal-box wide">
                    <div class="od-modal-header">
                        <h3>${this.fileIcon(f.type, 18)} ${this.escapeHtml(f.name)}</h3>
                        <button type="button" class="od-modal-close" id="od-close-preview">${this.uiIcon("close", 15)}</button>
                    </div>
                    <div class="od-preview-stage">
                        ${this.cardThumbSvg(f.type === "pdf" ? "pdf_red" : f.type === "excel" || f.type === "csv" ? "sheet_green" : "sheet_clean")}
                        <div class="od-modal-sub" style="margin-top:10px;">Náhled dokumentu • ${this.escapeHtml(f.owner)} • ${this.escapeHtml(f.modified)} • ${this.escapeHtml(f.size)}</div>
                    </div>
                    <div class="od-modal-footer">
                        <button type="button" class="od-card-open-btn" id="od-close-preview2">Zavřít</button>
                    </div>
                </div>
            </div>
        `;
    },

    // ========================================================================
    // POMOCNÉ METODY A UDÁLOSTI
    // ========================================================================
    rerenderCurrentHost() {
        if (this.state.environment === "teams" && window.SandboxModules.teams && window.SandboxModules.teams.state?.activeRail === "onedrive") {
            window.SandboxModules.teams.render();
        } else {
            this.render();
        }
    },

    clampContextMenu() {
        if (!this.state?.contextMenu?.open || !this.container) return;
        const menu = this.container.querySelector(".od-context-menu");
        if (!menu) return;
        const rect = menu.getBoundingClientRect();
        const pad = 10;
        let x = this.state.contextMenu.x;
        let y = this.state.contextMenu.y;
        const vw = window.innerWidth;
        const vh = window.innerHeight;
        if (x + rect.width > vw - pad) x = Math.max(pad, vw - rect.width - pad);
        if (y + rect.height > vh - pad) y = Math.max(pad, vh - rect.height - pad);
        if (x < pad) x = pad;
        if (y < pad) y = pad;
        menu.style.left = `${x}px`;
        menu.style.top = `${y}px`;
        this.state.contextMenu.x = x;
        this.state.contextMenu.y = y;

        // Flip submenus left when near right edge & clamp vertically
        const sub = menu.querySelector(".od-ctx-sub");
        if (sub) {
            const mRect = menu.getBoundingClientRect();
            const sWidth = sub.offsetWidth || 195;
            if (mRect.right + sWidth > vw - pad) {
                sub.classList.add("flip-left");
            } else {
                sub.classList.remove("flip-left");
            }
            const sRect = sub.getBoundingClientRect();
            if (sRect.bottom > vh - pad) {
                sub.style.top = "auto";
                sub.style.bottom = "-4px";
            }
        }
    },

    openContextMenu(x, y, fileId) {
        const s = this.state;
        const variant = s.activeSection === "my_files" ? "my_files" : "home";
        const estH = variant === "my_files" ? 560 : 340;
        const clampedX = Math.max(10, Math.min(x, window.innerWidth - 255));
        const clampedY = Math.max(10, Math.min(y, window.innerHeight - estH));
        s.contextMenu = { open: true, x: clampedX, y: clampedY, fileId, variant, openSub: null };
        this.rerenderCurrentHost();
        this.clampContextMenu();
    },

    completeShareTask(msg) {
        const file = this.state.files.find(f => f.id === this.state.selectedFileId);
        if (file) {
            file.sharing = "Sdíleno";
            file.sharedDir = "by_me";
            file.sharedByYou = true;
            file.activity = "Vy nasdílel(a) tento soubor · právě teď";
        }
        this.rerenderCurrentHost();
        this.callbacks?.onAction?.({ action: "onedrive_share_link", completed: true });
        this.callbacks?.onInfo?.(msg);
    },

    saveFileToCloud(file) {
        if (!file || !file.local) return;
        file.local = false;
        file.modified = "Právě teď";
        file.modifiedSort = Date.now();
        file.activity = "Uloženo na OneDrive (cloud) · právě teď";
        this.rerenderCurrentHost();
        this.callbacks?.onAction?.({ action: "od_cloud_only", completed: true });
        this.callbacks?.onInfo?.(`Soubor „${file.name}“ byl uložen do cloudu OneDrive.`);
    },

    duplicateFile(file) {
        if (!file) return;
        const dotIdx = file.name.lastIndexOf(".");
        const copyName = dotIdx > 0 ? `${file.name.slice(0, dotIdx)} - kopie${file.name.slice(dotIdx)}` : `${file.name} - kopie`;
        const copy = Object.assign({}, file, {
            id: "f_copy_" + Date.now(),
            name: copyName,
            modified: "Právě teď",
            modifiedSort: Date.now(),
            activity: "Vytvořena kopie souboru",
            versions: [{ ver: "Verze 1.0", date: "Právě teď", author: "Jana Testovací", size: file.size || "—", current: true }]
        });
        this.state.files.unshift(copy);
        this.state.selectedFileId = copy.id;
        this.rerenderCurrentHost();
        this.callbacks?.onInfo?.(`Vytvořena kopie „${copyName}“.`);
    },

    bindEvents() {
        const c = this.container;
        const s = this.state;

        c.querySelectorAll("[data-launch-env]").forEach(el => {
            el.addEventListener("click", (e) => {
                e.stopPropagation();
                const env = el.getAttribute("data-launch-env");
                s.environment = env;
                if (env === "teams" && window.SandboxModules.teams) {
                    window.SandboxModules.teams.init(this.container, this.mission, this.callbacks);
                    window.SandboxModules.teams.state.launchedFromDesktop = true;
                    window.SandboxModules.teams.state.appsFlyoutOpen = true;
                    window.SandboxModules.teams.render();
                    return;
                }
                if (env === "outlook" && !s.outlookOneDriveLoaded) {
                    s.outlookAppsFlyoutOpen = true;
                }
                this.render();
            });
        });

        c.querySelector("#od-ol-rail-apps")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.outlookAppsFlyoutOpen = !s.outlookAppsFlyoutOpen;
            this.render();
        });
        c.querySelector("#od-ol-rail-cloud")?.addEventListener("click", () => {
            s.outlookOneDriveLoaded = true;
            s.outlookAppsFlyoutOpen = false;
            this.render();
        });
        c.querySelector("#od-ol-pick-onedrive")?.addEventListener("click", () => {
            s.outlookOneDriveLoaded = true;
            s.outlookAppsFlyoutOpen = false;
            this.render();
            this.callbacks?.onInfo?.("Aplikace OneDrive byla otevřena v prostředí Microsoft Outlook.");
        });
        c.querySelectorAll("[data-ol-app]").forEach(t => {
            t.addEventListener("click", () => {
                s.outlookAppsFlyoutOpen = false;
                this.render();
                this.callbacks?.onInfo?.("Tato aplikace v Outlooku je v ukázce pouze orientační. Vyber OneDrive.");
            });
        });
        c.querySelectorAll("[data-ol-footer]").forEach(b => {
            b.addEventListener("click", () => {
                s.outlookAppsFlyoutOpen = false;
                this.render();
                this.callbacks?.onInfo?.(b.getAttribute("data-ol-footer") === "options" ? "Možnosti panelu aplikací Outlook (ukázka)." : "Obchod s doplňky Microsoft 365 (ukázka).");
            });
        });
        c.querySelector("#od-ol-new-toggle")?.addEventListener("click", (e) => {
            e.preventDefault();
            s.outlookNewToggle = !s.outlookNewToggle;
            this.render();
            this.callbacks?.onInfo?.(s.outlookNewToggle ? "Ukázka přepínače Nový Outlook zapnuta." : "Klasický Outlook zobrazen.");
        });

        this.bindEmbeddedEvents(c);
    },

    bindEmbeddedEvents(c) {
        const s = this.state;
        this.attachGlobalListeners();

        // Clamp open menu immediately after host re-renders
        this.clampContextMenu();

        // Sidebar navigation
        c.querySelectorAll("[data-od-nav]").forEach(nav => {
            nav.addEventListener("click", () => {
                const target = nav.getAttribute("data-od-nav");
                s.activeSection = target;
                s.activeLibraryName = null;
                s.currentFolderId = null;
                s.activePersonFilter = null;
                s.contextMenu.open = false;
                if (target === "libraries_overview") {
                    this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
                }
                this.rerenderCurrentHost();
            });
        });

        c.querySelector("#od-bc-root")?.addEventListener("click", () => {
            s.currentFolderId = null;
            this.rerenderCurrentHost();
        });

        c.querySelectorAll("[data-od-shared-tab]").forEach(tab => {
            tab.addEventListener("click", () => {
                s.sharedSubTab = tab.getAttribute("data-od-shared-tab");
                this.rerenderCurrentHost();
            });
        });

        c.querySelectorAll("[data-od-person]").forEach(btn => {
            btn.addEventListener("click", () => {
                const p = btn.getAttribute("data-od-person");
                s.activePersonFilter = p || null;
                this.rerenderCurrentHost();
            });
        });

        c.querySelectorAll("[data-od-lib]").forEach(libEl => {
            libEl.addEventListener("click", () => {
                s.activeSection = "library";
                s.activeLibraryName = libEl.getAttribute("data-od-lib");
                s.currentFolderId = null;
                this.rerenderCurrentHost();
                this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
                this.callbacks?.onInfo?.(`Otevřena týmová knihovna: ${s.activeLibraryName}`);
            });
        });

        // + Vytvořit nebo nahrát
        c.querySelector("#od-btn-create-upload")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.createMenuOpen = !s.createMenuOpen;
            this.rerenderCurrentHost();
        });

        c.querySelectorAll("[data-od-create]").forEach(item => {
            item.addEventListener("click", (e) => {
                e.stopPropagation();
                const kind = item.getAttribute("data-od-create");
                s.createMenuOpen = false;
                if (kind === "folder") {
                    s.newFolderModalOpen = true;
                } else if (kind === "files" || kind === "folder_up") {
                    s.uploadMode = kind;
                    s.uploadModalOpen = true;
                } else {
                    s.newDocType = kind;
                    s.newDocModalOpen = true;
                }
                this.rerenderCurrentHost();
            });
        });

        // Upload modal
        c.querySelectorAll("[data-od-confirm-upload]").forEach(fileChoice => {
            fileChoice.addEventListener("click", () => {
                const fileName = fileChoice.getAttribute("data-od-confirm-upload");
                const isPlan = fileName === "Plan_obce_2026.docx";
                if (isPlan) {
                    const existing = s.files.find(x => x.id === "f_local_plan");
                    if (existing) {
                        existing.local = false;
                        existing.modified = "Právě teď";
                        existing.modifiedSort = Date.now();
                        existing.activity = "Nahráno do cloudu OneDrive · právě teď";
                        s.selectedFileId = existing.id;
                    }
                } else {
                    const ext = fileName.endsWith(".xlsx") ? "excel" : fileName.endsWith(".docx") ? "word" : "ppt";
                    const newFile = {
                        id: "f_new_" + Date.now(),
                        name: fileName,
                        type: ext,
                        modified: "Právě teď",
                        modifiedSort: Date.now(),
                        owner: "Jana Testovací",
                        size: ext === "ppt" ? "1,8 MB" : "420 kB",
                        sizeBytes: ext === "ppt" ? 1887436 : 430080,
                        sharing: "Soukromé",
                        activity: "Právě nahráno na OneDrive",
                        section: "both",
                        lib: s.activeLibraryName || "Moje soubory",
                        parentId: s.activeSection === "my_files" ? s.currentFolderId : null,
                        favorite: false,
                        versions: [{ ver: "Verze 1.0", date: "Právě teď", author: "Jana Testovací", size: ext === "ppt" ? "1,8 MB" : "420 kB", current: true }]
                    };
                    s.files.unshift(newFile);
                    s.selectedFileId = newFile.id;
                }
                s.uploadModalOpen = false;
                this.rerenderCurrentHost();
                if (isPlan && this.mission?.id === "m_onedrive_5") {
                    this.callbacks?.onAction?.({ action: "od_cloud_only", completed: true });
                } else {
                    this.callbacks?.onAction?.({ action: "onedrive_save_file", completed: true });
                }
                this.callbacks?.onInfo?.(`Soubor '${fileName}' byl úspěšně uložen na OneDrive.`);
            });
        });

        c.querySelectorAll("[data-od-confirm-upload-folder]").forEach(el => {
            el.addEventListener("click", () => {
                const name = el.getAttribute("data-od-confirm-upload-folder");
                s.files.unshift({
                    id: "f_dir_" + Date.now(),
                    name,
                    type: "folder",
                    modified: "Právě teď",
                    modifiedSort: Date.now(),
                    owner: "Jana Testovací",
                    size: "4 položky",
                    sizeBytes: 0,
                    sharing: "Soukromé",
                    activity: "Složka nahrána na OneDrive",
                    section: "my_files",
                    lib: s.activeLibraryName || "Moje soubory",
                    parentId: s.currentFolderId,
                    favorite: false
                });
                s.uploadModalOpen = false;
                this.rerenderCurrentHost();
                this.callbacks?.onAction?.({ action: "onedrive_save_file", completed: true });
                this.callbacks?.onInfo?.(`Složka '${name}' byla nahrána na OneDrive.`);
            });
        });

        c.querySelectorAll("#od-close-upload, #od-close-upload-btn").forEach(b => {
            b.addEventListener("click", () => { s.uploadModalOpen = false; this.rerenderCurrentHost(); });
        });

        // New folder modal
        c.querySelectorAll("#od-close-new-folder, #od-cancel-new-folder").forEach(b => {
            b.addEventListener("click", () => { s.newFolderModalOpen = false; this.rerenderCurrentHost(); });
        });
        c.querySelector("#od-confirm-new-folder")?.addEventListener("click", () => {
            const name = (c.querySelector("#od-new-folder-name")?.value || "").trim() || "Nová složka";
            const newFolder = {
                id: "f_folder_" + Date.now(),
                name,
                type: "folder",
                modified: "Právě teď",
                modifiedSort: Date.now(),
                owner: "Jana Testovací",
                size: "0 položek",
                sizeBytes: 0,
                sharing: "Soukromé",
                activity: "Složka vytvořena",
                section: "my_files",
                lib: s.activeLibraryName || "Moje soubory",
                parentId: s.currentFolderId,
                favorite: false
            };
            s.files.unshift(newFolder);
            s.selectedFileId = newFolder.id;
            s.newFolderModalOpen = false;
            s.activeSection = s.activeSection === "library" ? "library" : "my_files";
            this.rerenderCurrentHost();
            this.callbacks?.onInfo?.(`Složka „${name}“ byla vytvořena.`);
        });

        // New cloud document modal
        c.querySelectorAll("#od-close-new-doc, #od-cancel-new-doc").forEach(b => {
            b.addEventListener("click", () => { s.newDocModalOpen = false; this.rerenderCurrentHost(); });
        });
        c.querySelector("#od-confirm-new-doc")?.addEventListener("click", () => {
            const t = s.newDocType;
            const ext = t === "excel" ? ".xlsx" : t === "ppt" ? ".pptx" : ".docx";
            let name = (c.querySelector("#od-new-doc-name")?.value || "").trim() || `Dokument${ext}`;
            if (!name.includes(".")) name += ext;
            const newFile = {
                id: "f_doc_" + Date.now(),
                name,
                type: t,
                modified: "Právě teď",
                modifiedSort: Date.now(),
                owner: "Jana Testovací",
                size: "18 kB",
                sizeBytes: 18432,
                sharing: "Soukromé",
                activity: "Vytvořeno přímo na OneDrive",
                section: "both",
                lib: s.activeLibraryName || "Moje soubory",
                parentId: s.activeSection === "my_files" ? s.currentFolderId : null,
                favorite: false,
                versions: [{ ver: "Verze 1.0", date: "Právě teď", author: "Jana Testovací", size: "18 kB", current: true }]
            };
            s.files.unshift(newFile);
            s.selectedFileId = newFile.id;
            s.newDocModalOpen = false;
            this.rerenderCurrentHost();
            this.callbacks?.onAction?.({ action: "onedrive_save_file", completed: true });
            this.callbacks?.onInfo?.(`Dokument „${name}“ byl vytvořen v cloudu OneDrive.`);
        });

        // Type pills
        c.querySelectorAll("[data-od-type]").forEach(pill => {
            pill.addEventListener("click", () => {
                s.typeFilter = pill.getAttribute("data-od-type");
                this.rerenderCurrentHost();
                if (s.typeFilter !== "all") {
                    this.callbacks?.onAction?.({ action: "onedrive_search", completed: true });
                }
            });
        });
        c.querySelector("#od-pill-more")?.addEventListener("click", () => {
            this.callbacks?.onInfo?.("Další filtry typů: OneNote, Videa, Obrázky (ukázka).");
        });

        // Top search bar + real scope dropdown
        c.querySelector("#od-top-search-input")?.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
                s.searchQuery = e.target.value;
                this.rerenderCurrentHost();
                if (s.searchQuery.trim().length > 0) {
                    this.callbacks?.onAction?.({ action: "onedrive_search", completed: true });
                }
            }
        });
        c.querySelector("#od-top-search-btn")?.addEventListener("click", (e) => {
            e.stopPropagation();
            s.searchScopeOpen = !s.searchScopeOpen;
            this.rerenderCurrentHost();
        });
        c.querySelectorAll("[data-od-scope]").forEach(opt => {
            opt.addEventListener("click", (e) => {
                e.stopPropagation();
                s.searchScope = opt.getAttribute("data-od-scope");
                s.searchScopeOpen = false;
                this.rerenderCurrentHost();
            });
        });

        // Inline name filter
        c.querySelector("#od-filter-name-inp")?.addEventListener("input", (e) => {
            s.nameFilterQuery = e.target.value;
            this.rerenderCurrentHost();
            const inp = this.container.querySelector("#od-filter-name-inp");
            if (inp) {
                inp.focus();
                inp.setSelectionRange(inp.value.length, inp.value.length);
            }
            if (s.nameFilterQuery.trim().length >= 2) {
                this.callbacks?.onAction?.({ action: "onedrive_search", completed: true });
            }
        });

        // Table column sorting
        c.querySelectorAll("[data-od-sort]").forEach(th => {
            th.addEventListener("click", () => {
                const col = th.getAttribute("data-od-sort");
                if (s.sortBy === col) {
                    s.sortDir = s.sortDir === "asc" ? "desc" : "asc";
                } else {
                    s.sortBy = col;
                    s.sortDir = col === "modified" ? "desc" : "asc";
                }
                this.rerenderCurrentHost();
            });
        });

        // File rows
        c.querySelectorAll("[data-od-file]").forEach(row => {
            const fId = row.getAttribute("data-od-file");
            row.addEventListener("click", () => {
                s.selectedFileId = fId;
                s.contextMenu.open = false;
                this.rerenderCurrentHost();
            });
            row.addEventListener("dblclick", () => {
                const f = s.files.find(x => x.id === fId);
                if (f && f.type === "folder") {
                    s.activeSection = "my_files";
                    s.currentFolderId = f.id;
                    s.selectedFileId = null;
                    this.rerenderCurrentHost();
                } else if (f) {
                    s.previewFileId = f.id;
                    s.previewModalOpen = true;
                    this.rerenderCurrentHost();
                }
            });
            row.addEventListener("contextmenu", (e) => {
                e.preventDefault();
                e.stopPropagation();
                s.selectedFileId = fId;
                this.openContextMenu(e.clientX, e.clientY, fId);
            });
        });

        c.querySelectorAll("[data-od-dots]").forEach(btn => {
            btn.addEventListener("click", (e) => {
                e.stopPropagation();
                const fId = btn.getAttribute("data-od-dots");
                s.selectedFileId = fId;
                const rect = btn.getBoundingClientRect();
                this.openContextMenu(rect.left - 160, rect.bottom + 4, fId);
            });
        });

        c.querySelectorAll("[data-od-quick-share]").forEach(btn => {
            btn.addEventListener("click", (e) => {
                e.stopPropagation();
                s.selectedFileId = btn.getAttribute("data-od-quick-share");
                s.shareModalOpen = true;
                this.rerenderCurrentHost();
            });
        });

        c.querySelectorAll("[data-od-quick-fav]").forEach(btn => {
            btn.addEventListener("click", (e) => {
                e.stopPropagation();
                const f = s.files.find(x => x.id === btn.getAttribute("data-od-quick-fav"));
                if (!f) return;
                f.favorite = !f.favorite;
                this.rerenderCurrentHost();
                this.callbacks?.onInfo?.(f.favorite ? `„${f.name}“ přidáno do oblíbených.` : `„${f.name}“ odebráno z oblíbených.`);
            });
        });

        // Open card / meeting / media
        c.querySelectorAll("[data-od-open-card]").forEach(el => {
            el.addEventListener("click", () => {
                const fId = el.getAttribute("data-od-open-card");
                const f = s.files.find(x => x.id === fId);
                if (f) {
                    s.selectedFileId = f.id;
                    s.previewFileId = f.id;
                    s.previewModalOpen = true;
                    this.rerenderCurrentHost();
                } else {
                    this.callbacks?.onInfo?.("Otevírám dokument (ukázka).");
                }
            });
        });

        // Trash actions
        c.querySelectorAll("[data-od-restore-trash]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-od-restore-trash");
                const idx = s.trash.findIndex(x => x.id === id);
                if (idx === -1) return;
                const [item] = s.trash.splice(idx, 1);
                item.modified = "Obnoveno právě teď";
                item.modifiedSort = Date.now();
                item.section = item.section || "my_files";
                s.files.unshift(item);
                this.rerenderCurrentHost();
                this.callbacks?.onInfo?.(`Soubor „${item.name}“ byl obnoven z Koše.`);
            });
        });
        c.querySelector("#od-empty-trash")?.addEventListener("click", () => {
            s.trash = [];
            this.rerenderCurrentHost();
            this.callbacks?.onInfo?.("Koš byl vyprázdněn.");
        });

        // Command bar actions
        c.querySelector("#od-clear-selection")?.addEventListener("click", () => {
            s.selectedFileId = null;
            s.detailsDrawerOpen = false;
            this.rerenderCurrentHost();
        });
        c.querySelector("#od-cmd-details")?.addEventListener("click", () => {
            s.detailsDrawerOpen = !s.detailsDrawerOpen;
            this.rerenderCurrentHost();
        });
        c.querySelector("#od-close-drawer")?.addEventListener("click", () => {
            s.detailsDrawerOpen = false;
            this.rerenderCurrentHost();
        });
        c.querySelector("#od-drawer-share")?.addEventListener("click", () => { s.shareModalOpen = true; this.rerenderCurrentHost(); });
        c.querySelector("#od-drawer-versions")?.addEventListener("click", () => { s.versionModalOpen = true; this.rerenderCurrentHost(); });
        c.querySelector("#od-drawer-cloud")?.addEventListener("click", () => this.saveFileToCloud(s.files.find(x => x.id === s.selectedFileId)));

        c.querySelector("#od-cmd-open")?.addEventListener("click", () => {
            const f = s.files.find(x => x.id === s.selectedFileId);
            if (f && f.type === "folder") {
                s.activeSection = "my_files";
                s.currentFolderId = f.id;
                s.selectedFileId = null;
                this.rerenderCurrentHost();
            } else if (f) {
                s.previewFileId = f.id;
                s.previewModalOpen = true;
                this.rerenderCurrentHost();
            }
        });
        c.querySelector("#od-cmd-location")?.addEventListener("click", () => {
            const f = s.files.find(x => x.id === s.selectedFileId);
            if (!f) return;
            if (f.lib === "Moje soubory") {
                s.activeSection = "my_files";
                s.currentFolderId = f.parentId || null;
            } else {
                s.activeSection = "library";
                s.activeLibraryName = f.lib;
                this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
            }
            this.rerenderCurrentHost();
            this.callbacks?.onInfo?.(`Otevřeno umístění: ${f.lib}`);
        });
        c.querySelector("#od-cmd-share")?.addEventListener("click", () => { s.shareModalOpen = true; this.rerenderCurrentHost(); });
        c.querySelector("#od-cmd-copy-link")?.addEventListener("click", () => this.completeShareTask("Odkaz na soubor byl zkopírován do schránky."));
        c.querySelector("#od-cmd-versions")?.addEventListener("click", () => {
            const f = s.files.find(x => x.id === s.selectedFileId);
            if (!f || f.type === "folder") return;
            s.versionModalOpen = true;
            this.rerenderCurrentHost();
        });
        c.querySelector("#od-cmd-delete")?.addEventListener("click", () => this.deleteFileById(s.selectedFileId));
        c.querySelector("#od-cmd-favorite")?.addEventListener("click", () => {
            const f = s.files.find(x => x.id === s.selectedFileId);
            if (!f) return;
            f.favorite = !f.favorite;
            this.rerenderCurrentHost();
            this.callbacks?.onInfo?.(f.favorite ? `„${f.name}“ přidáno do oblíbených.` : `„${f.name}“ odebráno z oblíbených.`);
        });
        c.querySelector("#od-cmd-shortcut")?.addEventListener("click", () => {
            this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
            this.callbacks?.onInfo?.("Zástupce na sdílenou knihovnu byl přidán.");
        });
        c.querySelector("#od-cmd-download")?.addEventListener("click", () => {
            this.callbacks?.onInfo?.("Stahování je v této ukázce simulováno – soubor by se uložil do složky Stažené.");
        });
        c.querySelector("#od-cmd-cloud")?.addEventListener("click", () => this.saveFileToCloud(s.files.find(x => x.id === s.selectedFileId)));
        c.querySelector("#od-cmd-more")?.addEventListener("click", (e) => {
            e.stopPropagation();
            if (!s.selectedFileId) return;
            const rect = e.currentTarget.getBoundingClientRect();
            this.openContextMenu(rect.left, rect.bottom + 4, s.selectedFileId);
        });

        // Context menu submenu hover
        c.querySelectorAll("[data-od-sub]").forEach(item => {
            item.addEventListener("mouseenter", () => {
                const subName = item.getAttribute("data-od-sub");
                if (s.contextMenu.openSub !== subName) {
                    s.contextMenu.openSub = subName;
                    this.rerenderCurrentHost();
                }
            });
        });

        // Context menu actions
        c.querySelectorAll("[data-od-ctx]").forEach(item => {
            item.addEventListener("click", (e) => {
                e.stopPropagation();
                const act = item.getAttribute("data-od-ctx");
                const fileId = s.contextMenu.fileId || s.selectedFileId;
                const file = s.files.find(x => x.id === fileId);
                s.contextMenu.open = false;
                s.contextMenu.openSub = null;

                if (act === "cloud_save") {
                    this.saveFileToCloud(file);
                } else if (act === "open" || act === "open_web" || act === "open_app") {
                    if (file && file.type === "folder") {
                        s.activeSection = "my_files";
                        s.currentFolderId = file.id;
                        s.selectedFileId = null;
                        this.rerenderCurrentHost();
                    } else if (file) {
                        s.previewFileId = file.id;
                        s.previewModalOpen = true;
                        this.rerenderCurrentHost();
                    }
                } else if (act === "preview") {
                    if (file) {
                        s.previewFileId = file.id;
                        s.previewModalOpen = true;
                    }
                    this.rerenderCurrentHost();
                } else if (act === "open_location") {
                    if (file) {
                        if (file.lib === "Moje soubory") {
                            s.activeSection = "my_files";
                            s.currentFolderId = file.parentId || null;
                        } else {
                            s.activeSection = "library";
                            s.activeLibraryName = file.lib;
                            this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
                        }
                        this.rerenderCurrentHost();
                        this.callbacks?.onInfo?.(`Otevřeno umístění: ${file.lib}`);
                    }
                } else if (act === "share" || act === "manage_access") {
                    s.selectedFileId = fileId;
                    s.shareModalOpen = true;
                    this.rerenderCurrentHost();
                } else if (act === "copy_link") {
                    s.selectedFileId = fileId;
                    this.completeShareTask("Odkaz na dokument byl zkopírován do schránky.");
                } else if (act === "delete") {
                    this.deleteFileById(fileId);
                } else if (act === "favorite") {
                    if (file) {
                        file.favorite = !file.favorite;
                        this.rerenderCurrentHost();
                        this.callbacks?.onInfo?.(file.favorite ? `„${file.name}“ přidáno do oblíbených.` : `„${file.name}“ odebráno z oblíbených.`);
                    }
                } else if (act === "shortcut" || act === "shortcut_my" || act === "shortcut_lib") {
                    this.rerenderCurrentHost();
                    this.callbacks?.onAction?.({ action: "onedrive_libraries", completed: true });
                    this.callbacks?.onInfo?.("Zástupce na sdílenou knihovnu byl přidán.");
                } else if (act === "download") {
                    this.rerenderCurrentHost();
                    this.callbacks?.onInfo?.("Stahování je v této ukázce simulováno.");
                } else if (act === "rename") {
                    s.renameFileId = fileId;
                    s.renameModalOpen = true;
                    this.rerenderCurrentHost();
                } else if (act === "move") {
                    s.moveFileId = fileId;
                    s.moveModalOpen = true;
                    this.rerenderCurrentHost();
                } else if (act === "copy" || act === "duplicate") {
                    if (this.mission?.id === "m_onedrive_2") {
                        this.rerenderCurrentHost();
                        this.callbacks?.onMistake?.("Kopie souboru vytváří duplicitu. Místo kopírování použij sdílení odkazem na jeden originál.");
                    } else {
                        this.duplicateFile(file);
                    }
                } else if (act === "offline") {
                    if (file) {
                        file.offline = !file.offline;
                        this.rerenderCurrentHost();
                        this.callbacks?.onInfo?.(file.offline ? `„${file.name}“ bude dostupné i v offline režimu.` : `Offline režim vypnut pro „${file.name}“.`);
                    }
                } else if (act === "versions") {
                    if (file && file.type !== "folder") {
                        s.selectedFileId = fileId;
                        s.versionModalOpen = true;
                    }
                    this.rerenderCurrentHost();
                } else if (act === "details") {
                    s.selectedFileId = fileId;
                    s.detailsDrawerOpen = true;
                    this.rerenderCurrentHost();
                } else if (act === "auto_flow" || act === "auto_rule" || act === "automate") {
                    this.rerenderCurrentHost();
                    this.callbacks?.onInfo?.("Automatizace (Power Automate) je v ukázce orientační.");
                }
            });
        });

        // Rename modal
        c.querySelectorAll("#od-close-rename, #od-cancel-rename").forEach(b => {
            b.addEventListener("click", () => { s.renameModalOpen = false; this.rerenderCurrentHost(); });
        });
        c.querySelector("#od-confirm-rename")?.addEventListener("click", () => {
            const f = s.files.find(x => x.id === s.renameFileId);
            const val = (c.querySelector("#od-rename-input")?.value || "").trim();
            if (f && val) {
                f.name = val;
                f.modified = "Právě teď";
                f.modifiedSort = Date.now();
                this.callbacks?.onInfo?.(`Soubor byl přejmenován na „${val}“.`);
            }
            s.renameModalOpen = false;
            this.rerenderCurrentHost();
        });

        // Move modal
        c.querySelectorAll("#od-close-move, #od-cancel-move").forEach(b => {
            b.addEventListener("click", () => { s.moveModalOpen = false; this.rerenderCurrentHost(); });
        });
        c.querySelectorAll("[data-od-move-target]").forEach(opt => {
            opt.addEventListener("click", () => {
                const f = s.files.find(x => x.id === s.moveFileId);
                const t = opt.getAttribute("data-od-move-target");
                if (f && t) {
                    if (t.startsWith("root:")) {
                        f.parentId = null;
                        f.lib = "Moje soubory";
                        f.section = "my_files";
                    } else if (t.startsWith("folder:")) {
                        f.parentId = t.slice(7);
                        f.lib = "Moje soubory";
                        f.section = "my_files";
                    } else if (t.startsWith("lib:")) {
                        f.parentId = null;
                        f.lib = t.slice(4);
                        f.section = "both";
                    }
                    this.callbacks?.onInfo?.(`Soubor „${f.name}“ byl přesunut.`);
                }
                s.moveModalOpen = false;
                this.rerenderCurrentHost();
            });
        });

        // Share modal
        c.querySelector("#od-share-perm-select")?.addEventListener("change", (e) => {
            s.sharePermission = e.target.value;
        });
        c.querySelector("#od-share-recipient")?.addEventListener("input", (e) => {
            s.shareRecipient = e.target.value;
        });
        c.querySelector("#od-confirm-copy-link")?.addEventListener("click", () => {
            const permText = s.sharePermission === "view" ? "Pouze čtení" : "Může upravovat";
            s.shareModalOpen = false;
            this.completeShareTask(`Odkaz zkopírován (oprávnění: ${permText}).`);
        });
        c.querySelector("#od-confirm-send-share")?.addEventListener("click", () => {
            const permText = s.sharePermission === "view" ? "Pouze čtení" : "Může upravovat";
            s.shareModalOpen = false;
            this.completeShareTask(`Dokument nasdílen přes odkaz (${permText}) bez vytváření duplicit.`);
        });
        c.querySelector("#od-close-share")?.addEventListener("click", () => {
            s.shareModalOpen = false;
            this.rerenderCurrentHost();
        });

        // Version History modal (FIXED m_onedrive_4: Close/Cancel do NOT pass!)
        c.querySelectorAll("[data-od-restore-ver]").forEach(btn => {
            btn.addEventListener("click", () => {
                const idx = parseInt(btn.getAttribute("data-od-restore-ver"), 10);
                const file = s.files.find(f => f.id === s.selectedFileId);
                if (!file) return;
                if (!file.versions) {
                    file.versions = [
                        { ver: "Verze 2.0", date: "Dnes 11:20", author: "Jana Testovací", size: file.size || "13,1 kB", current: true },
                        { ver: "Verze 1.0 (Původní verze)", date: "Včera 17:05", author: "Jana Testovací", size: "12,4 kB", current: false }
                    ];
                }
                const targetVer = file.versions[idx];
                if (!targetVer) return;
                file.versions.forEach(v => { v.current = false; });
                const nextNum = (file.versions.length + 1).toFixed(1);
                file.versions.unshift({
                    ver: `Verze ${nextNum} (Obnoveno z: ${targetVer.ver})`,
                    date: "Právě teď",
                    author: "Jana Testovací",
                    size: targetVer.size,
                    current: true
                });
                file.modified = "Právě teď";
                file.modifiedSort = Date.now();
                file.size = targetVer.size;
                file.activity = `Obnovena verze (${targetVer.ver}) · právě teď`;
                s.versionModalOpen = false;
                this.rerenderCurrentHost();
                this.callbacks?.onAction?.({ action: "onedrive_versioning", completed: true });
                this.callbacks?.onInfo?.(`Předchozí verze (${targetVer.ver}) byla obnovena jako nová aktuální verze!`);
            });
        });
        c.querySelectorAll("#od-close-versions, #od-close-versions2").forEach(b => {
            b.addEventListener("click", () => {
                s.versionModalOpen = false;
                this.rerenderCurrentHost();
            });
        });

        // Preview modal
        c.querySelectorAll("#od-close-preview, #od-close-preview2").forEach(b => {
            b.addEventListener("click", () => { s.previewModalOpen = false; this.rerenderCurrentHost(); });
        });

        // Backdrop click closes modals without triggering mission completion
        c.querySelectorAll(".od-modal-backdrop").forEach(bd => {
            bd.addEventListener("click", (e) => {
                if (e.target !== bd) return;
                s.uploadModalOpen = false;
                s.newFolderModalOpen = false;
                s.newDocModalOpen = false;
                s.renameModalOpen = false;
                s.moveModalOpen = false;
                s.shareModalOpen = false;
                s.versionModalOpen = false;
                s.previewModalOpen = false;
                this.rerenderCurrentHost();
            });
        });
    },

    deleteFileById(fileId) {
        const s = this.state;
        const idx = s.files.findIndex(x => x.id === fileId);
        if (idx === -1) return;
        const [removed] = s.files.splice(idx, 1);
        removed.deletedAt = "Právě teď";
        s.trash.unshift(removed);
        if (s.selectedFileId === fileId) {
            s.selectedFileId = null;
            s.detailsDrawerOpen = false;
        }
        this.rerenderCurrentHost();
        this.callbacks?.onInfo?.(`„${removed.name}“ bylo přesunuto do Koše.`);
    }
};
