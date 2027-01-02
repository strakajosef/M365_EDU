/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT FORMS (forms.js) — Fluent 2 Upgrade
 * ============================================================================
 */

window.SandboxModules = window.SandboxModules || {};

(function () {
    const ORG_NAME = "Firma Příklad s.r.o.";
    const CURRENT_USER = "Jana Testovací";
    const CURRENT_USER_INITIALS = "JT";

    const THEMES = [
        { id: "mint", name: "Máta a nebe", css: "linear-gradient(135deg, #d7f3e8 0%, #c6e6fa 100%)", accent: "#036c70" },
        { id: "wave", name: "Teplá vlna", css: "linear-gradient(135deg, #e5b3a3 0%, #cf846e 100%)", accent: "#8c4a38" },
        { id: "teal", name: "Tyrkysová", css: "linear-gradient(135deg, #bde4e2 0%, #e4f5f4 100%)", accent: "#03787c" },
        { id: "blue", name: "Modrý horizont", css: "linear-gradient(135deg, #dbeafe 0%, #c7d2fe 100%)", accent: "#1d4ed8" },
        { id: "violet", name: "Fialový opar", css: "linear-gradient(135deg, #ede9fe 0%, #fce7f3 100%)", accent: "#6d28d9" },
        { id: "peach", name: "Broskvová", css: "linear-gradient(135deg, #ffedd5 0%, #fecaca 100%)", accent: "#c2410c" },
        { id: "slate", name: "Minimalistická", css: "linear-gradient(135deg, #f1f5f9 0%, #cbd5e1 100%)", accent: "#334155" }
    ];

    const ICONS = {
        waffle: `<svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="1.5" y="1.5" width="3" height="3" rx="0.5"/><rect x="6.5" y="1.5" width="3" height="3" rx="0.5"/><rect x="11.5" y="1.5" width="3" height="3" rx="0.5"/><rect x="1.5" y="6.5" width="3" height="3" rx="0.5"/><rect x="6.5" y="6.5" width="3" height="3" rx="0.5"/><rect x="11.5" y="6.5" width="3" height="3" rx="0.5"/><rect x="1.5" y="11.5" width="3" height="3" rx="0.5"/><rect x="6.5" y="11.5" width="3" height="3" rx="0.5"/><rect x="11.5" y="11.5" width="3" height="3" rx="0.5"/></svg>`,
        help: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path d="M9.2 9a3 3 0 1 1 5.1 2.1c-.8.7-1.8 1.2-1.8 2.4v.5"/><circle cx="12.5" cy="17.5" r="0.8" fill="currentColor" stroke="none"/></svg>`,
        info: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="9.5"/><path d="M12 11v5.5"/><circle cx="12" cy="7.5" r="0.9" fill="currentColor" stroke="none"/></svg>`,
        close: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>`,
        cloudCheck: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M6.5 18.5h11a4 4 0 0 0 .8-7.9A5.5 5.5 0 0 0 7.7 9a3.8 3.8 0 0 0-1.2 9.5Z"/><path d="m9.5 13.5 1.8 1.8 3.5-3.6"/></svg>`,
        chevDown: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>`,
        chevUp: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 15 6-6 6 6"/></svg>`,
        newForm: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/></svg>`,
        newQuiz: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="m8 11 2 2 4-4M8 16h8"/></svg>`,
        upload: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5M4 20h16"/></svg>`,
        clock: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>`,
        doc: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3h9l4 4v14H6z"/><path d="M14 3v4h4M9 12h6M9 16h6"/></svg>`,
        bookmark: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M6 4h12v16l-6-4-6 4z"/></svg>`,
        people: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.5"/><path d="M3 19c0-3 2.7-5 6-5s6 2 6 5"/><circle cx="17" cy="9" r="2.5"/><path d="M16 14.5c2.8.3 5 2 5 4.5"/></svg>`,
        star: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linejoin="round"><path d="m12 3 2.8 5.7 6.2.9-4.5 4.4 1.1 6.2L12 17.3 6.4 20.2l1.1-6.2L3 9.6l6.2-.9z"/></svg>`,
        list: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/></svg>`,
        grid: `<svg width="15" height="15" viewBox="0 0 24 24" fill="currentColor"><rect x="3" y="3" width="8" height="8" rx="1.5"/><rect x="13" y="3" width="8" height="8" rx="1.5"/><rect x="3" y="13" width="8" height="8" rx="1.5"/><rect x="13" y="13" width="8" height="8" rx="1.5"/></svg>`,
        palette: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3a9 9 0 0 0 0 18c1.1 0 2-.9 2-2 0-.5-.2-1-.5-1.3-.3-.4-.5-.8-.5-1.3 0-1.1.9-2 2-2h2.2A3.8 3.8 0 0 0 21 10.6 7.8 7.8 0 0 0 12 3Z"/><circle cx="7.5" cy="10.5" r="1" fill="currentColor" stroke="none"/><circle cx="10.5" cy="7.5" r="1" fill="currentColor" stroke="none"/><circle cx="15" cy="7.5" r="1" fill="currentColor" stroke="none"/></svg>`,
        settings: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09a1.65 1.65 0 0 0-1-1.51 1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09a1.65 1.65 0 0 0 1.51-1 1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33h.01a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82v.01a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1Z"/></svg>`,
        eye: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>`,
        sendTriangle: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"><path d="m4 4 17 8-17 8 3.5-8z"/></svg>`,
        chart: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>`,
        present: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="12" rx="2"/><path d="M12 16v4M8 20h8"/></svg>`,
        more: `<svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor"><circle cx="5" cy="12" r="1.8"/><circle cx="12" cy="12" r="1.8"/><circle cx="19" cy="12" r="1.8"/></svg>`,
        tplGrid: `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M3 10h18M12 10v11"/></svg>`,
        link: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M10 13a5 5 0 0 0 7.1 0l2.8-2.8a5 5 0 0 0-7.1-7.1L11.2 4.7"/><path d="M14 11a5 5 0 0 0-7.1 0l-2.8 2.8a5 5 0 0 0 7.1 7.1l1.6-1.6"/></svg>`,
        invite: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="9.5" cy="8.5" r="3.5"/><path d="M3 19c0-2.8 2.8-5 6.5-5 1.3 0 2.5.3 3.5.7"/><path d="M18 14v6M15 17h6"/></svg>`,
        qr: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><path d="M14 14h3v3h-3zM20 14v3M14 20h7"/></svg>`,
        embed: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m8 8-5 4 5 4M16 8l5 4-5 4M13.5 5l-3 14"/></svg>`,
        desktop: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><rect x="2" y="4" width="20" height="13" rx="2"/><path d="M8 21h8M12 17v4"/></svg>`,
        mobile: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><rect x="6" y="2" width="12" height="20" rx="2.5"/><path d="M11 18h2"/></svg>`,
        choice: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"><circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="3.5" fill="currentColor" stroke="none"/></svg>`,
        textType: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M8.5 9.5h7M12 9.5V15"/></svg>`,
        rating: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M7 11v9H4a1 1 0 0 1-1-1v-7a1 1 0 0 1 1-1h3Zm0 0 4-7a2 2 0 0 1 2 2v4h5.5a2 2 0 0 1 2 2.4l-1.2 6A2 2 0 0 1 17.3 20H7"/></svg>`,
        date: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M16 3v4M8 3v4M3 10h18"/></svg>`,
        ranking: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M7 4v16M4 7l3-3 3 3M17 20V4M14 17l3 3 3-3"/></svg>`,
        likert: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 10h18M9 10v9M15 10v9"/></svg>`,
        nps: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><path d="M4.5 17a8.5 8.5 0 1 1 15 0"/><path d="m12 13 4-4"/><circle cx="12" cy="13" r="1.4" fill="currentColor" stroke="none"/></svg>`,
        section: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="4" width="13" height="13" rx="2"/><path d="M8 20h10a2 2 0 0 0 2-2V8"/></svg>`,
        arrowUp: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5M6 11l6-6 6 6"/></svg>`,
        arrowDown: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 5v14M6 13l6 6 6-6"/></svg>`,
        copy: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>`,
        trash: `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/></svg>`,
        check: `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12 5 5 9-10"/></svg>`,
        excel: `<svg width="15" height="15" viewBox="0 0 24 24" fill="currentColor"><rect x="3" y="4" width="18" height="16" rx="2" fill="#107c41"/><path d="m8 8 4 8M12 8l-4 8" stroke="#fff" stroke-width="2" stroke-linecap="round"/><path d="M14 9h4M14 12h4M14 15h4" stroke="#fff" stroke-width="1.5" stroke-linecap="round"/></svg>`,
        outlookBadge: `<svg width="15" height="15" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2" fill="#0078d4"/><path d="m3 7 9 6 9-6" fill="none" stroke="#fff" stroke-width="1.6"/></svg>`,
        teamsBadge: `<svg width="15" height="15" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="3" fill="#5059c9"/><path d="M8 9h8M12 9v7" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/></svg>`,
        msLogo: `<svg width="18" height="18" viewBox="0 0 20 20" aria-hidden="true"><rect x="1" y="1" width="8.5" height="8.5" fill="#f25022"/><rect x="10.5" y="1" width="8.5" height="8.5" fill="#7fba00"/><rect x="1" y="10.5" width="8.5" height="8.5" fill="#00a4ef"/><rect x="10.5" y="10.5" width="8.5" height="8.5" fill="#ffb900"/></svg>`
    };

    const QUESTION_TYPES = [
        { type: "choice", label: "Volba", icon: ICONS.choice },
        { type: "text", label: "Text", icon: ICONS.textType },
        { type: "rating", label: "Hodnocení", icon: ICONS.rating },
        { type: "date", label: "Datum", icon: ICONS.date },
        { type: "ranking", label: "Pořadová škála", icon: ICONS.ranking },
        { type: "likert", label: "Likertova škála", icon: ICONS.likert },
        { type: "upload", label: "Nahrát soubor", icon: ICONS.upload },
        { type: "nps", label: "Net Promoter Score®", icon: ICONS.nps },
        { type: "section", label: "Oddíl", icon: ICONS.section }
    ];

    function escapeHtml(value) {
        return String(value ?? "").replace(/[&<>"']/g, ch => ({
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        }[ch]));
    }

    function createDefaultSettings() {
        return {
            audience: "org",           // 'anyone' | 'org' | 'specific'
            specificPeople: "",
            recordName: true,
            oneResponsePerPerson: false,
            acceptResponses: true,
            hasStartDate: false,
            startDate: "",
            hasEndDate: false,
            endDate: "",
            hasDuration: false,
            durationMinutes: 15,
            shuffleQuestions: false,
            hideQuestionNumbers: false,
            showProgressBar: false,
            hideSubmitAnother: false,
            hasCustomThankYou: false,
            customThankYou: "Děkujeme! Vaše odpověď byla úspěšně uložena.",
            saveResponses: true,
            editResponses: false,
            allowReceipt: false,
            emailNotification: false,
            smartEmails: false,
            autoShowResults: true
        };
    }

    function createQuestionByType(type, id) {
        if (type === "choice") {
            return {
                id,
                type: "choice",
                title: "Nová otázka s výběrem",
                subtitle: "",
                showSubtitle: false,
                options: ["Možnost 1", "Možnost 2"],
                multiSelect: false,
                required: false,
                points: 1,
                correctOptions: [0]
            };
        }
        if (type === "text") {
            return {
                id,
                type: "text",
                title: "Zadejte svou textovou odpověď",
                subtitle: "",
                showSubtitle: false,
                longAnswer: false,
                required: false,
                points: 1
            };
        }
        if (type === "rating") {
            return {
                id,
                type: "rating",
                title: "Jak hodnotíte celkový průběh?",
                subtitle: "",
                showSubtitle: false,
                levels: 5,
                required: false,
                points: 1
            };
        }
        if (type === "date") {
            return {
                id,
                type: "date",
                title: "Vyberte preferované datum",
                subtitle: "",
                showSubtitle: false,
                required: false,
                points: 0
            };
        }
        if (type === "ranking") {
            return {
                id,
                type: "ranking",
                title: "Seřaďte možnosti podle priority",
                subtitle: "",
                showSubtitle: false,
                options: ["Rychlost vyřízení", "Přehlednost návodu", "Podpora lektora"],
                required: false,
                points: 0
            };
        }
        if (type === "likert") {
            return {
                id,
                type: "likert",
                title: "Vyjádřete míru souhlasu s tvrzeními",
                subtitle: "",
                showSubtitle: false,
                rows: ["Obsah byl srozumitelný", "Tempo školení vyhovovalo"],
                columns: ["Rozhodně nesouhlasím", "Nesouhlasím", "Neutrální", "Souhlasím", "Rozhodně souhlasím"],
                required: false,
                points: 0
            };
        }
        if (type === "upload") {
            return {
                id,
                type: "upload",
                title: "Nahrajte podpůrný dokument",
                subtitle: "Max. 1 soubor, velikost do 10 MB",
                showSubtitle: true,
                required: false,
                points: 0
            };
        }
        if (type === "nps") {
            return {
                id,
                type: "nps",
                title: "Jak pravděpodobné je, že nás doporučíte kolegovi?",
                subtitle: "",
                showSubtitle: false,
                minLabel: "Vůbec nepravděpodobné",
                maxLabel: "Velmi pravděpodobné",
                required: false,
                points: 0
            };
        }
        return {
            id,
            type: "section",
            title: "Nový oddíl",
            subtitle: "Popis oddílu",
            showSubtitle: true,
            required: false,
            points: 0
        };
    }

    function createTemplateSvg(kind) {
        if (kind === "feedback") {
            return `<svg viewBox="0 0 220 124" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTplFb" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#2ea3d7"/><stop offset="100%" stop-color="#48b9e6"/></linearGradient></defs><rect width="220" height="124" fill="url(#fmTplFb)"/><text x="110" y="25" text-anchor="middle" fill="#fff" font-size="13" font-weight="600" font-family="Segoe UI,sans-serif">Zpětná vazba</text><rect x="46" y="42" width="128" height="82" rx="8" fill="#fff" opacity="0.96"/><rect x="60" y="57" width="98" height="9" rx="4.5" fill="#e5e7eb"/><circle cx="32" cy="56" r="14" fill="#fb923c"/><circle cx="27" cy="53" r="1.8" fill="#1f2937"/><circle cx="37" cy="53" r="1.8" fill="#1f2937"/><path d="M26 60q6 6 12 0" fill="none" stroke="#1f2937" stroke-width="1.8" stroke-linecap="round"/><g transform="translate(55,80)"><path d="m11 0 3.3 6.7 7.4 1.1-5.4 5.2 1.3 7.3L11 16.8l-6.6 3.5 1.3-7.3-5.4-5.2 7.4-1.1z" fill="#60a5fa"/><path transform="translate(24,0)" d="m11 0 3.3 6.7 7.4 1.1-5.4 5.2 1.3 7.3L11 16.8l-6.6 3.5 1.3-7.3-5.4-5.2 7.4-1.1z" fill="#60a5fa"/><path transform="translate(48,0)" d="m11 0 3.3 6.7 7.4 1.1-5.4 5.2 1.3 7.3L11 16.8l-6.6 3.5 1.3-7.3-5.4-5.2 7.4-1.1z" fill="#60a5fa"/><path transform="translate(72,0)" d="m11 0 3.3 6.7 7.4 1.1-5.4 5.2 1.3 7.3L11 16.8l-6.6 3.5 1.3-7.3-5.4-5.2 7.4-1.1z" fill="none" stroke="#9ca3af" stroke-width="1.5"/><path transform="translate(96,0)" d="m11 0 3.3 6.7 7.4 1.1-5.4 5.2 1.3 7.3L11 16.8l-6.6 3.5 1.3-7.3-5.4-5.2 7.4-1.1z" fill="none" stroke="#9ca3af" stroke-width="1.5"/></g></svg>`;
        }
        if (kind === "registration") {
            return `<svg viewBox="0 0 220 124" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTplRg" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#f2a679"/><stop offset="100%" stop-color="#e5804b"/></linearGradient></defs><rect width="220" height="124" fill="url(#fmTplRg)"/><text x="110" y="25" text-anchor="middle" fill="#fff" font-size="13" font-weight="600" font-family="Segoe UI,sans-serif">Registrace</text><rect x="44" y="42" width="132" height="82" rx="8" fill="#fff"/><rect x="58" y="57" width="18" height="18" rx="4" fill="#fff" stroke="#d97757" stroke-width="1.8"/><path d="m62 66 3.5 3.5 6.5-6.5" fill="none" stroke="#d97757" stroke-width="2" stroke-linecap="round"/><rect x="86" y="61" width="70" height="8" rx="4" fill="#e5e7eb"/><rect x="58" y="88" width="18" height="18" rx="4" fill="#fff" stroke="#d97757" stroke-width="1.8"/><path d="m62 97 3.5 3.5 6.5-6.5" fill="none" stroke="#d97757" stroke-width="2" stroke-linecap="round"/><rect x="86" y="92" width="70" height="8" rx="4" fill="#e5e7eb"/></svg>`;
        }
        if (kind === "survey") {
            return `<svg viewBox="0 0 220 124" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTplSv" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#4e73df"/><stop offset="100%" stop-color="#6b8be6"/></linearGradient></defs><rect width="220" height="124" fill="url(#fmTplSv)"/><text x="110" y="25" text-anchor="middle" fill="#fff" font-size="13" font-weight="600" font-family="Segoe UI,sans-serif">Průzkum</text><g transform="rotate(-12 110 85)"><rect x="48" y="46" width="136" height="86" rx="8" fill="#fff" opacity="0.96"/><rect x="94" y="64" width="68" height="8" rx="4" fill="#e5e7eb"/><rect x="94" y="80" width="54" height="8" rx="4" fill="#e5e7eb"/><rect x="94" y="96" width="44" height="8" rx="4" fill="#93c5fd"/></g><circle cx="76" cy="96" r="26" fill="#e0f2fe"/><path d="M76 96V70a26 26 0 0 1 24 16z" fill="#38bdf8"/><path d="M76 96l24-10a26 26 0 0 1-14 34z" fill="#1d4ed8"/><path d="M76 96l10 24a26 26 0 0 1-24-40z" fill="#0f766e"/></svg>`;
        }
        if (kind === "quiz") {
            return `<svg viewBox="0 0 220 124" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTplQz" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#e382b6"/><stop offset="100%" stop-color="#d55d9a"/></linearGradient></defs><rect width="220" height="124" fill="url(#fmTplQz)"/><text x="110" y="25" text-anchor="middle" fill="#fff" font-size="13" font-weight="600" font-family="Segoe UI,sans-serif">Kvíz</text><g transform="rotate(8 120 82)"><rect x="44" y="42" width="144" height="84" rx="8" fill="#fff"/><circle cx="64" cy="64" r="10" fill="#86efac"/><path d="m60 64 2.8 2.8 5.2-5.2" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round"/><rect x="82" y="59" width="84" height="9" rx="4.5" fill="#e5e7eb"/><circle cx="64" cy="94" r="10" fill="#fca5a5"/><path d="m60.5 90.5 7 7m0-7-7 7" stroke="#fff" stroke-width="2" stroke-linecap="round"/><rect x="82" y="89" width="68" height="9" rx="4.5" fill="#fef3c7"/></g></svg>`;
        }
        return `<svg viewBox="0 0 220 96"><rect x="34" y="10" width="90" height="52" rx="5" fill="#eef2ff" stroke="#cbd5e1"/><rect x="88" y="6" width="96" height="56" rx="5" fill="#312e81"/><rect x="96" y="16" width="44" height="5" rx="2" fill="#a5b4fc"/><rect x="96" y="26" width="62" height="4" rx="2" fill="#6366f1"/><rect x="18" y="34" width="102" height="54" rx="5" fill="#fff" stroke="#cbd5e1"/><rect x="26" y="42" width="86" height="38" rx="3" fill="#4f46e5"/><rect x="34" y="50" width="38" height="5" rx="2" fill="#fff"/><rect x="34" y="60" width="54" height="4" rx="2" fill="#c7d2fe"/><rect x="110" y="38" width="90" height="48" rx="5" fill="#f0fdfa" stroke="#99f6e4"/><rect x="120" y="48" width="42" height="5" rx="2" fill="#0f766e"/><rect x="120" y="58" width="64" height="4" rx="2" fill="#99f6e4"/></svg>`;
    }

    function createCardThumbSvg(kind) {
        if (kind === "mint") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTm1" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#c9f0e2"/><stop offset="55%" stop-color="#d7eefc"/><stop offset="100%" stop-color="#a8dcfa"/></linearGradient></defs><rect width="240" height="120" fill="url(#fmTm1)"/></svg>`;
        }
        if (kind === "network") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><rect width="240" height="120" fill="#e6f0fb"/><g stroke="#3b82f6" stroke-width="1" opacity="0.5"><line x1="20" y1="90" x2="80" y2="40"/><line x1="80" y1="40" x2="145" y2="70"/><line x1="145" y1="70" x2="180" y2="25"/><line x1="80" y1="40" x2="180" y2="25"/><line x1="145" y1="70" x2="220" y2="95"/><line x1="180" y1="25" x2="220" y2="95"/><line x1="20" y1="90" x2="145" y2="70"/><line x1="60" y1="108" x2="145" y2="70"/></g><g fill="#1d4ed8"><circle cx="20" cy="90" r="3"/><circle cx="80" cy="40" r="4"/><circle cx="145" cy="70" r="3.5"/><circle cx="180" cy="25" r="4"/><circle cx="220" cy="95" r="3"/><circle cx="60" cy="108" r="2.5"/></g></svg>`;
        }
        if (kind === "desk") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><rect width="240" height="120" fill="#181a1f"/><rect x="70" y="34" width="96" height="62" rx="4" fill="#ffffff"/><rect x="192" y="24" width="7" height="72" rx="3" fill="#e5e7eb" transform="rotate(14 196 60)"/><circle cx="28" cy="54" r="24" fill="#0f1115" stroke="#374151" stroke-width="4"/><circle cx="28" cy="54" r="14" fill="#3f2718"/><rect x="10" y="96" width="220" height="8" rx="4" fill="#2c313c"/></svg>`;
        }
        if (kind === "orange") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><rect width="240" height="120" fill="#ffffff"/><circle cx="192" cy="36" r="28" fill="#fef3c7"/><rect x="150" y="54" width="52" height="46" rx="8" fill="#f97316"/><circle cx="176" cy="38" r="12" fill="#fed7aa"/><rect x="26" y="76" width="70" height="28" rx="6" fill="#ffedd5"/><rect x="38" y="84" width="44" height="5" rx="2" fill="#fb923c"/><rect x="38" y="93" width="30" height="4" rx="2" fill="#fdba74"/></svg>`;
        }
        if (kind === "teal") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><rect width="240" height="120" fill="#03787c"/><circle cx="204" cy="24" r="40" fill="rgba(255,255,255,0.08)"/><circle cx="38" cy="110" r="48" fill="rgba(255,255,255,0.08)"/><rect x="64" y="42" width="112" height="36" rx="6" fill="rgba(255,255,255,0.18)"/></svg>`;
        }
        if (kind === "quizRed") {
            return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><rect width="240" height="120" fill="#fff1f2"/><path d="M0 0h240v120H0z" fill="#e11d48" opacity="0.88"/><circle cx="30" cy="24" r="18" fill="#fff" opacity="0.2"/><circle cx="212" cy="96" r="26" fill="#fff" opacity="0.16"/><text x="120" y="74" text-anchor="middle" fill="#fff" font-size="38" font-weight="800" font-family="Segoe UI,sans-serif" letter-spacing="4">KVÍZ</text></svg>`;
        }
        return `<svg viewBox="0 0 240 120" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="fmTmDef" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#f59e0b"/><stop offset="100%" stop-color="#fbbf24"/></linearGradient></defs><rect width="240" height="120" fill="url(#fmTmDef)"/><circle cx="118" cy="60" r="32" fill="#fde68a"/><circle cx="107" cy="52" r="4" fill="#78350f"/><circle cx="129" cy="52" r="4" fill="#78350f"/><path d="M104 70q14 14 28 0" fill="none" stroke="#78350f" stroke-width="4" stroke-linecap="round"/></svg>`;
    }

    function createWaveBackdropSvg(theme) {
        if (theme !== "wave") return "";
        return `
            <svg class="fm-wave-backdrop-svg" viewBox="0 0 1440 900" preserveAspectRatio="none" aria-hidden="true">
                <path d="M0 540 C260 470, 520 690, 820 560 C1120 430, 1290 520, 1440 460 L1440 900 L0 900 Z" fill="rgba(255,255,255,0.12)"/>
                <path d="M0 640 C310 560, 620 790, 960 640 C1190 540, 1340 600, 1440 560 L1440 900 L0 900 Z" fill="rgba(180,83,61,0.22)"/>
                <path d="M0 580 C240 500, 560 720, 880 570 C1180 430, 1320 520, 1440 470" fill="none" stroke="rgba(255,255,255,0.38)" stroke-width="2"/>
                <path d="M0 690 C320 620, 640 830, 980 680 C1220 575, 1340 620, 1440 590" fill="none" stroke="rgba(255,255,255,0.24)" stroke-width="1.5"/>
                <path d="M0 320 C220 260, 480 410, 760 280 C1080 140, 1290 250, 1440 190" fill="none" stroke="rgba(255,255,255,0.18)" stroke-width="1.5"/>
            </svg>
        `;
    }

    function generateQrSvg(text, size) {
        const dim = 21;
        let hash = 2166136261;
        const str = String(text || "https://forms.cloud.microsoft/r/ukazka");
        for (let i = 0; i < str.length; i++) {
            hash ^= str.charCodeAt(i);
            hash = Math.imul(hash, 16777619);
        }
        const cells = [];
        const isFinder = (r, c) =>
            (r < 7 && c < 7) || (r < 7 && c >= dim - 7) || (r >= dim - 7 && c < 7);
        const finderBit = (r, c) => {
            const lr = r >= dim - 7 ? r - (dim - 7) : r;
            const lc = c >= dim - 7 ? c - (dim - 7) : c;
            if (lr === 0 || lr === 6 || lc === 0 || lc === 6) return true;
            if (lr >= 2 && lr <= 4 && lc >= 2 && lc <= 4) return true;
            return false;
        };
        let seed = hash >>> 0;
        const cellSize = size / dim;
        for (let r = 0; r < dim; r++) {
            for (let c = 0; c < dim; c++) {
                let on = false;
                if (isFinder(r, c)) {
                    on = finderBit(r, c);
                } else {
                    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
                    on = ((seed >>> 24) & 1) === 1;
                }
                if (on) {
                    cells.push(`<rect x="${(c * cellSize).toFixed(2)}" y="${(r * cellSize).toFixed(2)}" width="${(cellSize + 0.25).toFixed(2)}" height="${(cellSize + 0.25).toFixed(2)}" fill="#111827"/>`);
                }
            }
        }
        return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" role="img" aria-label="QR kód formuláře"><rect width="${size}" height="${size}" fill="#ffffff"/>${cells.join("")}</svg>`;
    }

    function createInitialHomeForms() {
        return [
            {
                id: "hf_1",
                title: "Formulář bez názvu",
                owner: CURRENT_USER,
                responses: 0,
                modified: "Dnes",
                thumb: "mint",
                theme: "mint",
                isQuiz: false,
                favorite: false,
                shared: false,
                filled: false,
                description: "Stručný popis dotazníku...",
                questions: []
            },
            {
                id: "hf_2",
                title: "Průzkum interní komunikace #2",
                owner: "Karel Příklad",
                responses: 10,
                modified: "Včera",
                thumb: "network",
                theme: "blue",
                isQuiz: false,
                favorite: true,
                shared: true,
                filled: false,
                description: "Pomozte nám zlepšit informovanost napříč týmy.",
                questions: [
                    { id: 1, type: "choice", title: "Který kanál pro vás funguje nejlépe?", subtitle: "", showSubtitle: false, options: ["Microsoft Teams", "E-mail (Outlook)", "Intranet"], multiSelect: false, required: true, points: 0 },
                    { id: 2, type: "rating", title: "Jak hodnotíte přehlednost týdenních zpráv?", subtitle: "", showSubtitle: false, levels: 5, required: false, points: 0 }
                ]
            },
            {
                id: "hf_3",
                title: "Jak ovládám aplikace Microsoft 365",
                owner: CURRENT_USER,
                responses: 11,
                modified: "Před 2 dny",
                thumb: "desk",
                theme: "slate",
                isQuiz: false,
                favorite: true,
                shared: false,
                filled: false,
                description: "Krátká sebehodnoticí anketa před školením.",
                questions: [
                    { id: 1, type: "choice", title: "Kterou aplikaci používáte nejčastěji?", subtitle: "", showSubtitle: false, options: ["Teams", "Outlook", "OneNote", "Forms"], multiSelect: true, required: true, points: 0 },
                    { id: 2, type: "text", title: "Které téma byste chtěli procvičit nejvíce?", subtitle: "", showSubtitle: false, longAnswer: true, required: false, points: 0 }
                ]
            },
            {
                id: "hf_4",
                title: "Zpětná vazba ke školení 2026",
                owner: "Karel Příklad",
                responses: 138,
                modified: "Před týdnem",
                thumb: "orange",
                theme: "peach",
                isQuiz: false,
                favorite: false,
                shared: true,
                filled: false,
                description: "Děkujeme, že si uděláte minutu na zhodnocení kurzu.",
                questions: [
                    { id: 1, type: "nps", title: "Jak pravděpodobně byste školení doporučili kolegům?", subtitle: "", showSubtitle: false, minLabel: "Vůbec ne", maxLabel: "Rozhodně ano", required: true, points: 0 },
                    { id: 2, type: "choice", title: "Byla délka workshopu přiměřená?", subtitle: "", showSubtitle: false, options: ["Ano, přesně tak akorát", "Příliš krátká", "Příliš dlouhá"], multiSelect: false, required: true, points: 0 }
                ]
            },
            {
                id: "hf_5",
                title: "Znalostní kvíz – Novinky M365",
                owner: "Petra Nováková",
                responses: 42,
                modified: "9. 6. 2026",
                thumb: "quizRed",
                theme: "wave",
                isQuiz: true,
                favorite: false,
                shared: true,
                filled: true,
                filledAt: "9. 6. 2026 8:20",
                description: "Vyzkoušejte si, co už víte o moderní spolupráci.",
                questions: [
                    { id: 1, type: "choice", title: "Co slouží k týmovému chatu a schůzkám?", subtitle: "", showSubtitle: false, options: ["Microsoft Teams", "Microsoft Excel", "OneDrive"], multiSelect: false, required: true, points: 1, correctOptions: [0] }
                ]
            },
            {
                id: "hf_6",
                title: "Anketa – Týmový den 2026",
                owner: CURRENT_USER,
                responses: 24,
                modified: "Minulý měsíc",
                thumb: "teal",
                theme: "teal",
                isQuiz: false,
                favorite: false,
                shared: false,
                filled: false,
                description: "Hlasujte o místě a programu společného setkání.",
                questions: [
                    { id: 1, type: "choice", title: "Který program vás nejvíce láká?", subtitle: "", showSubtitle: false, options: ["Workshop spolupráce", "Venkovní aktivita", "Deskové hry"], multiSelect: false, required: true, points: 0 },
                    { id: 2, type: "date", title: "Který termín se vám nejvíce hodí?", subtitle: "", showSubtitle: false, required: false, points: 0 }
                ]
            }
        ];
    }

    function buildPresetTemplate(templateKey) {
        if (templateKey === "feedback") {
            return {
                title: "Zpětná vazba na akci",
                description: "Pomozte nám zlepšovat budoucí setkání – zabere to jen 2 minuty.",
                theme: "blue",
                isQuiz: false,
                questions: [
                    { id: 1, type: "rating", title: "Jak jste byli celkově spokojeni s akcí?", subtitle: "", showSubtitle: false, levels: 5, required: true, points: 0 },
                    { id: 2, type: "choice", title: "Splnila akce vaše očekávání?", subtitle: "", showSubtitle: false, options: ["Zcela splnila", "Spíše splnila", "Částečně", "Nesplnila"], multiSelect: false, required: true, points: 0 },
                    { id: 3, type: "text", title: "Co můžeme příště udělat ještě lépe?", subtitle: "", showSubtitle: false, longAnswer: true, required: false, points: 0 }
                ]
            };
        }
        if (templateKey === "registration") {
            return {
                title: "Registrace na workshop",
                description: "Vyplňte prosím krátkou přihlášku pro rezervaci místa.",
                theme: "peach",
                isQuiz: false,
                questions: [
                    { id: 1, type: "text", title: "Vaše jméno a oddělení", subtitle: "", showSubtitle: false, longAnswer: false, required: true, points: 0 },
                    { id: 2, type: "choice", title: "Vyberte preferovaný termín", subtitle: "", showSubtitle: false, options: ["Úterý 10:00 – 11:30", "Středa 14:00 – 15:30", "Čtvrtek 09:00 – 10:30"], multiSelect: false, required: true, points: 0 },
                    { id: 3, type: "date", title: "Preferované datum individuální konzultace", subtitle: "", showSubtitle: false, required: false, points: 0 }
                ]
            };
        }
        if (templateKey === "survey") {
            return {
                title: "Týmový průzkum spolupráce",
                description: "Rychlý průzkum spokojenosti s digitálními nástroji.",
                theme: "blue",
                isQuiz: false,
                questions: [
                    { id: 1, type: "likert", title: "Ohodnoťte následující oblasti práce na dálku", subtitle: "", showSubtitle: false, rows: ["Sdílení dokumentů", "Online porady", "Rychlost komunikace"], columns: ["Nesouhlasím", "Spíše ne", "Neutrální", "Spíše ano", "Souhlasím"], required: true, points: 0 },
                    { id: 2, type: "nps", title: "Jak pravděpodobně byste doporučili naše postupy novým kolegům?", subtitle: "", showSubtitle: false, minLabel: "Vůbec ne", maxLabel: "Rozhodně ano", required: true, points: 0 }
                ]
            };
        }
        if (templateKey === "quiz") {
            return {
                title: "Rychlý znalostní kvíz M365",
                description: "Otestujte si své znalosti během tří krátkých otázek.",
                theme: "violet",
                isQuiz: true,
                questions: [
                    { id: 1, type: "choice", title: "Který nástroj v M365 slouží pro ukládání osobních pracovních souborů v cloudu?", subtitle: "", showSubtitle: false, options: ["OneDrive", "Forms", "Planner"], multiSelect: false, required: true, points: 1, correctOptions: [0] },
                    { id: 2, type: "choice", title: "Kde nejlépe zřídíte sdílené poznámky z projektových porad?", subtitle: "", showSubtitle: false, options: ["Microsoft OneNote", "Kalkulačka", "Malování"], multiSelect: false, required: true, points: 1, correctOptions: [0] }
                ]
            };
        }
        return {
            title: "Formulář bez názvu",
            description: "",
            theme: "mint",
            isQuiz: false,
            questions: []
        };
    }

    function createSeededResponsesForQuestions(questions, count) {
        if (!count || !questions.length) return [];
        const samples = [];
        const textSnippets = [
            "Velmi přehledný obsah a praktické ukázky přímo z praxe.",
            "Uvítal(a) bych ještě více času na vlastní vyzkoušení.",
            "Skvělé tempo a jasné vysvětlení tipů v Microsoft 365.",
            "Doporučuji přidat krátký tahák ke stažení do Teams."
        ];
        for (let i = 0; i < count; i++) {
            const ans = {};
            questions.forEach((q, qi) => {
                if (q.type === "choice" && q.options?.length) {
                    const idx = (i + qi) % q.options.length === 0 ? 0 : ((i * 2 + qi) % q.options.length);
                    ans[q.id] = q.multiSelect ? [q.options[idx]] : q.options[idx];
                } else if (q.type === "rating") {
                    ans[q.id] = i % 5 === 0 ? 4 : 5;
                } else if (q.type === "nps") {
                    const pool = [9, 10, 8, 9, 7, 10, 8, 9, 10, 6, 9, 8];
                    ans[q.id] = pool[i % pool.length];
                } else if (q.type === "text") {
                    ans[q.id] = textSnippets[i % textSnippets.length];
                } else if (q.type === "date") {
                    ans[q.id] = `2026-06-${String(10 + (i % 15)).padStart(2, "0")}`;
                } else if (q.type === "ranking" && q.options?.length) {
                    ans[q.id] = [...q.options];
                }
            });
            samples.push({ id: `r_${i + 1}`, respondent: `Kolega ${i + 1}`, answers: ans });
        }
        return samples;
    }

    function shortUrlFromLong(longUrl) {
        let h = 0;
        for (let i = 0; i < longUrl.length; i++) {
            h = (Math.imul(31, h) + longUrl.charCodeAt(i)) | 0;
        }
        const code = Math.abs(h).toString(36).slice(0, 6).padEnd(6, "x");
        return `https://forms.cloud.microsoft/r/${code}`;
    }

    function formatDateLabel() {
        const d = new Date(Date.now() + 14 * 86400000);
        return `${d.getDate()}. ${d.getMonth() + 1}. ${d.getFullYear()}`;
    }

    window.SandboxModules.forms = {
        state: null,
        container: null,
        callbacks: null,
        mission: null,
        _docKeyHandler: null,
        _docClickHandler: null,
        _copyTimer: null,

        init(container, mission, callbacks) {
            this.destroy();
            this.container = container;
            this.mission = mission || null;
            this.callbacks = callbacks || {};

            const action = mission?.targetCondition?.action;
            const missionId = mission?.id || "";

            const isLiveRespondent = action === "forms_fill_quiz";
            const startInEditor = missionId === "m_forms_2" || missionId === "m_forms_3" || action === "forms_admin_settings" || action === "forms_automation";

            let view = "home";
            let isQuiz = false;
            let formTitle = "Formulář bez názvu";
            let formDesc = "";
            let theme = "mint";
            let questions = [];
            let quickStartExpanded = true;
            let seededResponses = [];

            if (isLiveRespondent) {
                view = "respondent";
                isQuiz = true;
                theme = "wave";
                formTitle = "Víte víc? Otestujte se v kvízu";
                formDesc = "";
                questions = [
                    {
                        id: 1,
                        type: "choice",
                        title: "Kolik procent seniorů z průzkumu o digitální gramotnosti je online denně?",
                        subtitle: "",
                        showSubtitle: false,
                        options: ["61 %", "46 %", "22 %"],
                        multiSelect: false,
                        required: true,
                        points: 1,
                        correctOptions: [1]
                    },
                    {
                        id: 2,
                        type: "choice",
                        title: "Který z těchto nástrojů v Microsoft 365 neslouží primárně ke komunikaci?",
                        subtitle: "",
                        showSubtitle: false,
                        options: ["Microsoft Teams", "Microsoft Outlook", "Microsoft Word"],
                        multiSelect: false,
                        required: true,
                        points: 1,
                        correctOptions: [2]
                    },
                    {
                        id: 3,
                        type: "choice",
                        title: "Co znamená služba OneDrive v Microsoft 365?",
                        subtitle: "",
                        showSubtitle: false,
                        options: ["Cloudové úložiště souborů a spolupráce", "Grafický editor videí", "Firemní telefonní ústředna"],
                        multiSelect: false,
                        required: true,
                        points: 1,
                        correctOptions: [0]
                    }
                ];
            } else if (missionId === "m_forms_2" || action === "forms_admin_settings") {
                view = "editor";
                formTitle = "Průzkum spokojenosti se školením";
                formDesc = "Pomozte nám vyhodnotit přínos posledního workshopu.";
                theme = "mint";
                questions = [
                    { id: 1, type: "choice", title: "Jak jste byli spokojeni s průběhem školení?", subtitle: "", showSubtitle: false, options: ["Velmi spokojen(a)", "Spíše spokojen(a)", "Nespokojen(a)"], multiSelect: false, required: true, points: 0 },
                    { id: 2, type: "rating", title: "Ohodnoťte přínos praktických ukázek", subtitle: "", showSubtitle: false, levels: 5, required: false, points: 0 },
                    { id: 3, type: "text", title: "Co dalšího byste se chtěli naučit?", subtitle: "", showSubtitle: false, longAnswer: true, required: false, points: 0 }
                ];
                quickStartExpanded = false;
                seededResponses = createSeededResponsesForQuestions(questions, 8);
            } else if (missionId === "m_forms_3" || action === "forms_automation") {
                view = "editor";
                formTitle = "Hodnocení firemního workshopu";
                formDesc = "Vaše zpětná vazba nám pomůže připravit další setkání.";
                theme = "mint";
                questions = [
                    { id: 1, type: "choice", title: "Která část workshopu byla nejužitečnější?", subtitle: "", showSubtitle: false, options: ["Praktický sandbox", "Tipy do Outlooku", "Spolupráce v Teams", "Formuláře a automatizace"], multiSelect: false, required: true, points: 0 },
                    { id: 2, type: "rating", title: "Jak hodnotíte srozumitelnost výkladu?", subtitle: "", showSubtitle: false, levels: 5, required: true, points: 0 },
                    { id: 3, type: "nps", title: "Doporučili byste workshop ostatním kolegům?", subtitle: "", showSubtitle: false, minLabel: "Vůbec ne", maxLabel: "Rozhodně ano", required: false, points: 0 },
                    { id: 4, type: "text", title: "Prostor pro vaše poznámky a nápady", subtitle: "", showSubtitle: false, longAnswer: true, required: false, points: 0 }
                ];
                quickStartExpanded = false;
                seededResponses = createSeededResponsesForQuestions(questions, 12);
            } else if (startInEditor) {
                view = "editor";
            }

            const longUrl = `https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=ukazka-2026-eduarena-${Math.floor(1000 + Math.random() * 9000)}`;

            this.state = {
                view,                          // 'home' | 'editor' | 'responses' | 'respondent'
                isLiveRespondent,
                previewFrom: null,             // 'editor' when previewing
                previewDevice: "desktop",      // 'desktop' | 'mobile'
                urlBannerVisible: true,
                templatesExpanded: true,
                homeTab: "recent",             // 'recent' | 'mine' | 'filled' | 'shared' | 'favorites'
                homeViewMode: "grid",          // 'grid' | 'list'
                searchQuery: "",
                homeForms: createInitialHomeForms(),

                formId: "active_form",
                formTitle,
                formDesc,
                theme,
                isQuiz,
                questions,
                activeQuestionIndex: -1,
                quickStartExpanded,

                settingsOpen: false,
                styleOpen: false,
                templatesPopoverOpen: false,
                savedMenuOpen: false,
                moreMenuOpen: false,
                respMoreMenuOpen: false,
                settings: createDefaultSettings(),

                shareModalOpen: false,
                shareTab: "invite",            // 'invite' | 'qr' | 'embed'
                shareLongUrl: longUrl,
                shareShortened: false,
                shareCopied: false,
                shareInviteTo: "",
                shareInviteMsg: `Ahoj! Mohli byste věnovat 2 minuty vyplnění tohoto formuláře? Bylo by skvělé, kdybyste svou odpověď mohli odeslat do ${formatDateLabel()}. Děkujeme!`,
                shareOutlook: true,
                shareTeams: false,
                shareTipVisible: true,
                embedWidth: "640px",
                embedHeight: "480px",

                answers: {},
                validationErrors: {},
                submitted: false,
                showQuizResults: false,

                responsesList: seededResponses,
                ctxMenu: null                  // { x, y, kind: 'question'|'home', index, id }
            };

            this._docKeyHandler = (e) => {
                if (e.key === "Escape") {
                    const s = this.state;
                    if (!s) return;
                    if (s.ctxMenu || s.shareModalOpen || s.settingsOpen || s.styleOpen || s.templatesPopoverOpen || s.savedMenuOpen || s.moreMenuOpen || s.respMoreMenuOpen) {
                        s.ctxMenu = null;
                        s.shareModalOpen = false;
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        s.templatesPopoverOpen = false;
                        s.savedMenuOpen = false;
                        s.moreMenuOpen = false;
                        s.respMoreMenuOpen = false;
                        this.render();
                    }
                }
            };
            document.addEventListener("keydown", this._docKeyHandler);

            this._docClickHandler = () => {
                if (this.state?.ctxMenu) {
                    this.state.ctxMenu = null;
                    this.render();
                }
            };
            document.addEventListener("click", this._docClickHandler);

            this.render();
        },

        destroy() {
            if (this._docKeyHandler) {
                document.removeEventListener("keydown", this._docKeyHandler);
                this._docKeyHandler = null;
            }
            if (this._docClickHandler) {
                document.removeEventListener("click", this._docClickHandler);
                this._docClickHandler = null;
            }
            if (this._copyTimer) {
                clearTimeout(this._copyTimer);
                this._copyTimer = null;
            }
        },

        infoBeforeAction(infoMsg, actionPayload) {
            if (infoMsg) this.callbacks?.onInfo?.(infoMsg);
            if (actionPayload) this.callbacks?.onAction?.(actionPayload);
        },

        getShareUrl() {
            return this.state.shareShortened
                ? shortUrlFromLong(this.state.shareLongUrl)
                : this.state.shareLongUrl;
        },

        nextId() {
            return Math.max(0, ...this.state.questions.map(q => q.id || 0)) + 1;
        },

        getFilteredHomeForms() {
            const s = this.state;
            const q = s.searchQuery.trim().toLowerCase();
            return s.homeForms.filter(item => {
                if (s.homeTab === "mine" && item.owner !== CURRENT_USER) return false;
                if (s.homeTab === "filled" && !item.filled) return false;
                if (s.homeTab === "shared" && !item.shared) return false;
                if (s.homeTab === "favorites" && !item.favorite) return false;
                if (q && !item.title.toLowerCase().includes(q) && !item.owner.toLowerCase().includes(q)) return false;
                return true;
            });
        },

        render() {
            if (!this.container || !this.state) return;
            const s = this.state;
            const showChrome = !(s.view === "respondent" && s.isLiveRespondent);
            const showPreviewBar = s.view === "respondent" && !!s.previewFrom;
            const prevSettingsScroll = this.container.querySelector(".fm-drawer-body")?.scrollTop || 0;
            const prevBodyScroll = this.container.querySelector(".fm-editor-canvas, .fm-respondent-bg, .fm-body")?.scrollTop || 0;

            this.container.innerHTML = `
                <div class="fm-app" id="fm-root">
                    ${showChrome ? this.renderSuiteBar() : ""}
                    ${showChrome && s.urlBannerVisible ? this.renderUrlBanner() : ""}
                    ${showPreviewBar ? this.renderPreviewBar() : ""}

                    ${s.view === "home" ? `<div class="fm-body">${this.renderHome()}</div>` : ""}
                    ${s.view === "editor" ? this.renderEditor() : ""}
                    ${s.view === "responses" ? this.renderResponses() : ""}
                    ${s.view === "respondent" ? this.renderRespondent() : ""}

                    ${s.settingsOpen && s.view === "editor" ? this.renderSettingsDrawer() : ""}
                    ${s.styleOpen && s.view === "editor" ? this.renderStyleDrawer() : ""}
                    ${s.shareModalOpen ? this.renderShareModal() : ""}
                    ${s.ctxMenu ? this.renderContextMenu() : ""}
                </div>
            `;

            if (prevSettingsScroll) {
                const db = this.container.querySelector(".fm-drawer-body");
                if (db) db.scrollTop = prevSettingsScroll;
            }
            if (prevBodyScroll && s.view === "editor") {
                const sc = this.container.querySelector(".fm-editor-canvas");
                if (sc) sc.scrollTop = prevBodyScroll;
            }

            if (s.ctxMenu) this.clampContextMenu();
            this.bindEvents();
        },

        clampContextMenu() {
            const menu = this.container.querySelector(".fm-ctx-menu");
            if (!menu) return;
            const rect = menu.getBoundingClientRect();
            const pad = 8;
            let x = this.state.ctxMenu.x;
            let y = this.state.ctxMenu.y;
            if (x + rect.width > window.innerWidth - pad) x = Math.max(pad, window.innerWidth - rect.width - pad);
            if (y + rect.height > window.innerHeight - pad) y = Math.max(pad, window.innerHeight - rect.height - pad);
            if (x < pad) x = pad;
            if (y < pad) y = pad;
            menu.style.left = `${x}px`;
            menu.style.top = `${y}px`;
        },

        renderSuiteBar() {
            const s = this.state;
            const inDoc = s.view === "editor" || s.view === "responses";
            return `
                <header class="fm-suite-bar">
                    <div class="fm-suite-left">
                        <button type="button" class="fm-waffle-btn" data-fm-action="waffle" title="Spouštěč aplikací">${ICONS.waffle}</button>
                        <button type="button" class="fm-brand-btn" data-fm-action="home" title="Domovská stránka Forms">Forms</button>
                    </div>
                    ${inDoc ? `
                        <div class="fm-suite-center">
                            <input type="text" class="fm-suite-title-input" id="fm-suite-title" value="${escapeHtml(s.formTitle)}" aria-label="Název formuláře">
                            <button type="button" class="fm-saved-trigger" data-fm-action="toggle_saved_menu">
                                <span class="fm-saved-icon">${ICONS.cloudCheck}</span>
                                <span>- Uloženo</span>
                                ${ICONS.chevDown}
                            </button>
                            ${s.savedMenuOpen ? `
                                <div class="fm-saved-menu" data-fm-stop>
                                    <button type="button" class="fm-ctx-item" data-fm-action="home">Zpět na domovskou stránku</button>
                                    <button type="button" class="fm-ctx-item" data-fm-action="duplicate_current">Vytvořit kopii</button>
                                    <button type="button" class="fm-ctx-item" data-fm-action="open_settings">Nastavení formuláře</button>
                                </div>
                            ` : ""}
                        </div>
                    ` : `<div class="fm-suite-center"></div>`}
                    <div class="fm-suite-right">
                        <button type="button" class="fm-suite-icon-btn" data-fm-action="help" title="Nápověda">${ICONS.help}</button>
                        <span class="fm-avatar" title="${escapeHtml(CURRENT_USER)} (${escapeHtml(ORG_NAME)})">${escapeHtml(CURRENT_USER_INITIALS)}</span>
                    </div>
                </header>
            `;
        },

        renderUrlBanner() {
            return `
                <div class="fm-url-banner">
                    <div class="fm-url-banner-text">
                        <span class="fm-url-banner-icon">${ICONS.info}</span>
                        <span>Forms mají novou adresu URL: <strong>forms.cloud.microsoft</strong>. Stejná aplikace, lepší zabezpečení.</span>
                        <button type="button" class="fm-url-banner-link" data-fm-action="url_info">Další informace</button>
                    </div>
                    <button type="button" class="fm-banner-close" data-fm-action="dismiss_banner" title="Zavřít oznámení">${ICONS.close}</button>
                </div>
            `;
        },

        renderPreviewBar() {
            const s = this.state;
            return `
                <div class="fm-preview-bar">
                    <button type="button" class="fm-preview-back" data-fm-action="back_editor">← Zpět</button>
                    <div class="fm-device-toggle" role="tablist" aria-label="Režim náhledu">
                        <button type="button" class="fm-device-btn ${s.previewDevice === "desktop" ? "active" : ""}" data-fm-device="desktop">${ICONS.desktop} Počítač</button>
                        <button type="button" class="fm-device-btn ${s.previewDevice === "mobile" ? "active" : ""}" data-fm-device="mobile">${ICONS.mobile} Mobil</button>
                    </div>
                    <span style="font-size:12px; color:#616161;">Náhled – odpovědi se neodesílají</span>
                </div>
            `;
        },

        renderHome() {
            const s = this.state;
            const filtered = this.getFilteredHomeForms();
            const tabs = [
                { id: "recent", label: "Nedávné", icon: ICONS.clock },
                { id: "mine", label: "Moje formuláře", icon: ICONS.doc },
                { id: "filled", label: "Vyplněné formuláře", icon: ICONS.bookmark },
                { id: "shared", label: "Sdíleno se mnou", icon: ICONS.people },
                { id: "favorites", label: "Oblíbené", icon: ICONS.star }
            ];

            return `
                <div class="fm-home">
                    <div class="fm-home-actions">
                        <div class="fm-home-actions-left">
                            <button type="button" class="fm-pill-btn fm-pill-primary" data-fm-action="new_form">${ICONS.newForm} Nový formulář</button>
                            <button type="button" class="fm-pill-btn fm-pill-quiz" data-fm-action="new_quiz">${ICONS.newQuiz} Nový kvíz</button>
                            <button type="button" class="fm-pill-btn fm-pill-outline" data-fm-action="import">${ICONS.upload} Rychlý import</button>
                            <button type="button" class="fm-pill-btn fm-pill-subtle" data-fm-action="open_editor_direct">Editor dotazníku</button>
                        </div>
                        <button type="button" class="fm-toggle-templates-btn" data-fm-action="toggle_templates">
                            ${s.templatesExpanded ? "Skrýt šablony" : "Zobrazit šablony"}
                            ${s.templatesExpanded ? ICONS.chevUp : ICONS.chevDown}
                        </button>
                    </div>

                    ${s.templatesExpanded ? `
                        <h3 class="fm-section-heading">Prozkoumat šablony</h3>
                        <div class="fm-templates-row">
                            <div class="fm-tpl-card" data-fm-template="feedback" title="Zpětná vazba">
                                <div class="fm-tpl-visual">${createTemplateSvg("feedback")}</div>
                            </div>
                            <div class="fm-tpl-card" data-fm-template="registration" title="Registrace">
                                <div class="fm-tpl-visual">${createTemplateSvg("registration")}</div>
                            </div>
                            <div class="fm-tpl-card" data-fm-template="survey" title="Průzkum">
                                <div class="fm-tpl-visual">${createTemplateSvg("survey")}</div>
                            </div>
                            <div class="fm-tpl-card" data-fm-template="quiz" title="Kvíz">
                                <div class="fm-tpl-visual">${createTemplateSvg("quiz")}</div>
                            </div>
                            <div class="fm-tpl-card fm-tpl-gallery-card" data-fm-action="template_gallery" title="Galerie šablon">
                                <div class="fm-tpl-visual fm-tpl-gallery-visual">${createTemplateSvg("gallery")}</div>
                                <div class="fm-tpl-gallery-label">Galerie šablon →</div>
                            </div>
                        </div>
                    ` : ""}

                    <div class="fm-home-filter-bar">
                        <div class="fm-filter-tabs" role="tablist">
                            ${tabs.map(t => `
                                <button type="button" class="fm-filter-tab ${s.homeTab === t.id ? "active" : ""}" data-fm-home-tab="${t.id}">
                                    ${t.icon} <span>${escapeHtml(t.label)}</span>
                                </button>
                            `).join("")}
                        </div>
                        <div class="fm-filter-controls">
                            <input type="text" class="fm-search-input" id="fm-home-search" placeholder="Filtrovat podle klíčových slov" value="${escapeHtml(s.searchQuery)}" aria-label="Filtrovat podle klíčových slov">
                            <button type="button" class="fm-view-btn ${s.homeViewMode === "list" ? "active" : ""}" data-fm-view-mode="list" title="Zobrazení seznamu">${ICONS.list}</button>
                            <button type="button" class="fm-view-btn ${s.homeViewMode === "grid" ? "active" : ""}" data-fm-view-mode="grid" title="Zobrazení dlaždic">${ICONS.grid}</button>
                        </div>
                    </div>

                    ${filtered.length === 0 ? `
                        <div class="fm-empty-state">
                            <div style="font-weight:600; color:#242424; margin-bottom:4px;">Nebyly nalezeny žádné formuláře</div>
                            <div>Zkuste změnit filtr nebo vytvořte nový formulář tlačítkem „Nový formulář“.</div>
                        </div>
                    ` : s.homeViewMode === "grid" ? `
                        <div class="fm-forms-grid">
                            ${filtered.map(item => `
                                <div class="fm-form-card" data-fm-open-home="${escapeHtml(item.id)}" data-fm-home-ctx-id="${escapeHtml(item.id)}">
                                    <div class="fm-card-thumb">
                                        ${createCardThumbSvg(item.thumb)}
                                        ${item.favorite ? `<span class="fm-card-fav-badge" title="Oblíbené">★</span>` : ""}
                                        <button type="button" class="fm-card-more-btn" data-fm-card-more="${escapeHtml(item.id)}" title="Další akce">${ICONS.more}</button>
                                    </div>
                                    <div class="fm-card-meta">
                                        <div class="fm-card-title">${escapeHtml(item.title)}</div>
                                        ${item.filled ? `
                                            <div class="fm-card-filled-tag">Vyplněný formulář</div>
                                            <div class="fm-card-sub">Odesláno ${escapeHtml(item.filledAt || item.modified)}</div>
                                        ` : `
                                            <div class="fm-card-owner">${escapeHtml(item.owner)}</div>
                                            <div class="fm-card-sub">Počet odpovědí: ${Number(item.responses) || 0}</div>
                                        `}
                                    </div>
                                </div>
                            `).join("")}
                        </div>
                    ` : `
                        <div class="fm-forms-list">
                            <div class="fm-list-header">
                                <span>Název</span>
                                <span>Vlastník</span>
                                <span>Odpovědi</span>
                                <span>Upraveno</span>
                                <span>Akce</span>
                            </div>
                            ${filtered.map(item => `
                                <div class="fm-list-row" data-fm-open-home="${escapeHtml(item.id)}" data-fm-home-ctx-id="${escapeHtml(item.id)}">
                                    <div class="fm-list-title-cell">
                                        <span class="fm-list-dot" style="background:${item.isQuiz ? "#c026d3" : "#036c70"};"></span>
                                        <span style="overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">${escapeHtml(item.title)}</span>
                                        ${item.favorite ? `<span style="color:#d97706;">★</span>` : ""}
                                    </div>
                                    <span style="color:#616161;">${escapeHtml(item.owner)}</span>
                                    <span style="color:#616161;">${item.filled ? "Vyplněno" : `${Number(item.responses) || 0}`}</span>
                                    <span style="color:#616161;">${escapeHtml(item.modified)}</span>
                                    <button type="button" class="fm-list-more-btn" data-fm-card-more="${escapeHtml(item.id)}" title="Další akce">${ICONS.more}</button>
                                </div>
                            `).join("")}
                        </div>
                    `}
                </div>
            `;
        },

        renderEditorToolbar() {
            const s = this.state;
            const respCount = s.responsesList.length;
            return `
                <div class="fm-editor-toolbar">
                    <button type="button" class="fm-tb-btn ${s.styleOpen ? "active" : ""}" data-fm-action="style">${ICONS.palette} Styl</button>
                    <button type="button" class="fm-tb-btn ${s.settingsOpen ? "active" : ""}" data-fm-action="settings">${ICONS.settings} Nastavení</button>
                    <button type="button" class="fm-tb-btn" data-fm-action="preview">${ICONS.eye} Náhled</button>
                    <button type="button" class="fm-tb-share" data-fm-action="share">${ICONS.sendTriangle} Shromažďovat odpovědi</button>
                    <button type="button" class="fm-tb-responses ${s.view === "responses" ? "active" : ""}" data-fm-action="view_responses">
                        ${ICONS.chart} Zobrazit odpovědi
                        ${respCount > 0 ? `<span class="fm-tb-badge">${respCount}</span>` : ""}
                    </button>
                    <button type="button" class="fm-tb-btn" data-fm-action="present">${ICONS.present} Prezentovat</button>
                    <div class="fm-tb-more-wrap">
                        <button type="button" class="fm-tb-btn" data-fm-action="toggle_more" title="Další možnosti">${ICONS.more}</button>
                        ${s.moreMenuOpen ? `
                            <div class="fm-tb-more-menu" data-fm-stop>
                                <button type="button" class="fm-ctx-item" data-fm-add-q="section">${ICONS.section} Přidat oddíl</button>
                                <button type="button" class="fm-ctx-item" data-fm-action="copy_quick_link">${ICONS.link} Kopírovat odkaz</button>
                                <button type="button" class="fm-ctx-item" data-fm-action="print_stub">${ICONS.doc} Vytisknout formulář</button>
                                <div class="fm-ctx-sep"></div>
                                <button type="button" class="fm-ctx-item" data-fm-action="home">Zpět na domovskou stránku</button>
                            </div>
                        ` : ""}
                    </div>
                </div>
            `;
        },

        renderEditor() {
            const s = this.state;
            const themeClass = `fm-theme-${s.theme || "mint"}`;
            const drawerOpen = s.settingsOpen || s.styleOpen;
            const totalPts = s.questions.reduce((acc, q) => acc + (q.type !== "section" ? (Number(q.points) || 0) : 0), 0);

            return `
                <div class="fm-editor-shell">
                    <div class="fm-editor-canvas ${themeClass} ${drawerOpen ? "drawer-open" : ""}" id="fm-editor-canvas">
                        ${createWaveBackdropSvg(s.theme)}
                        ${this.renderEditorToolbar()}

                        <button type="button" class="fm-floating-templates" data-fm-action="toggle_tpl_popover" title="Šablony">
                            ${ICONS.tplGrid}
                            <span>Šablony</span>
                        </button>
                        ${s.templatesPopoverOpen ? `
                            <div class="fm-floating-tpl-popover" data-fm-stop>
                                <div style="font-size:12.5px; font-weight:600; margin-bottom:8px; color:#242424;">Použít hotovou šablonu</div>
                                <button type="button" class="fm-floating-tpl-item" data-fm-template="feedback">💬 Zpětná vazba na akci</button>
                                <button type="button" class="fm-floating-tpl-item" data-fm-template="registration">📋 Registrace na workshop</button>
                                <button type="button" class="fm-floating-tpl-item" data-fm-template="survey">📊 Týmový průzkum</button>
                                <button type="button" class="fm-floating-tpl-item" data-fm-template="quiz">🧠 Znalostní kvíz M365</button>
                            </div>
                        ` : ""}

                        <div class="fm-editor-card" data-fm-stop>
                            <div class="fm-editor-header-box">
                                <input type="text" class="fm-editor-title-input" id="fm-editor-title" value="${escapeHtml(s.formTitle)}" placeholder="Zadejte název formuláře" aria-label="Název formuláře">
                                <textarea class="fm-editor-desc-input" id="fm-editor-desc" rows="1" placeholder="Zadejte popis formuláře" aria-label="Popis formuláře">${escapeHtml(s.formDesc)}</textarea>
                                ${s.isQuiz ? `
                                    <div class="fm-quiz-meta-bar">
                                        <span class="fm-quiz-pill">Režim kvízu</span>
                                        <span>Celkem bodů: ${totalPts}</span>
                                    </div>
                                ` : ""}
                            </div>

                            ${s.questions.length > 0 ? `
                                <div class="fm-q-list">
                                    ${this.renderEditorQuestions()}
                                </div>
                            ` : ""}

                            <div class="fm-quick-start-wrap">
                                <button type="button" class="fm-qs-header-btn" data-fm-action="toggle_qs">
                                    <span class="fm-qs-circle-icon">${s.quickStartExpanded ? "×" : "+"}</span>
                                    <span>${s.questions.length === 0 ? "Rychlý start s" : "Přidat nový"}</span>
                                </button>
                                ${s.quickStartExpanded ? `
                                    <div class="fm-qs-grid">
                                        ${QUESTION_TYPES.map((qt, idx) => `
                                            <button type="button" class="fm-qs-btn ${idx === 0 && s.questions.length === 0 ? "is-primary" : ""}" data-fm-add-q="${qt.type}">
                                                <span class="fm-qs-btn-icon">${qt.icon}</span>
                                                <span>${escapeHtml(qt.label)}</span>
                                            </button>
                                        `).join("")}
                                    </div>
                                ` : ""}
                            </div>
                        </div>
                    </div>
                </div>
            `;
        },

        renderEditorQuestions() {
            const s = this.state;
            let qNum = 0;
            return s.questions.map((q, i) => {
                const isActive = s.activeQuestionIndex === i;
                const isSection = q.type === "section";
                if (!isSection) qNum++;
                const numLabel = isSection ? "" : `${qNum}.`;

                return `
                    <div class="fm-q-card ${isActive ? "active" : ""} ${isSection ? "is-section" : ""}" data-fm-q="${i}">
                        ${isActive ? `
                            <div class="fm-q-top-actions">
                                <button type="button" class="fm-q-icon-btn" data-fm-q-act="dup" data-idx="${i}" title="Duplikovat">${ICONS.copy}</button>
                                <button type="button" class="fm-q-icon-btn" data-fm-q-act="up" data-idx="${i}" title="Přesunout nahoru" ${i === 0 ? "disabled" : ""}>${ICONS.arrowUp}</button>
                                <button type="button" class="fm-q-icon-btn" data-fm-q-act="down" data-idx="${i}" title="Přesunout dolů" ${i === s.questions.length - 1 ? "disabled" : ""}>${ICONS.arrowDown}</button>
                                <button type="button" class="fm-q-icon-btn danger" data-fm-q-act="del" data-idx="${i}" title="Odstranit">${ICONS.trash}</button>
                            </div>
                        ` : ""}

                        <div class="fm-q-title-row">
                            ${numLabel ? `<span class="fm-q-num">${numLabel}</span>` : `<span class="fm-quiz-pill" style="font-size:10.5px;">Oddíl</span>`}
                            ${isActive ? `
                                <input type="text" class="fm-q-title-input" data-fm-q-title="${i}" value="${escapeHtml(q.title)}" placeholder="Otázka">
                            ` : `
                                <div class="fm-q-title-static">${escapeHtml(q.title)}${q.required && !isSection ? `<span class="fm-q-req-star">*</span>` : ""}</div>
                            `}
                            ${s.isQuiz && !isSection && !isActive && Number(q.points) > 0 ? `<span class="fm-q-pts-badge">${Number(q.points)} b.</span>` : ""}
                        </div>

                        ${isActive && q.showSubtitle ? `
                            <input type="text" class="fm-q-subtitle-input" data-fm-q-subtitle="${i}" value="${escapeHtml(q.subtitle || "")}" placeholder="Zadejte podtitulek">
                        ` : (!isActive && q.subtitle) ? `
                            <div class="fm-q-subtitle-static">${escapeHtml(q.subtitle)}</div>
                        ` : ""}

                        ${this.renderEditorQuestionBody(q, i, isActive)}

                        ${isActive && !isSection ? `
                            <div class="fm-q-footer-bar">
                                ${s.isQuiz ? `
                                    <label style="display:inline-flex; align-items:center; gap:6px; font-size:12.5px; margin-right:auto;">
                                        <span>Body:</span>
                                        <input type="number" min="0" max="100" class="fm-q-pts-input" data-fm-q-pts="${i}" value="${Number(q.points) || 0}">
                                    </label>
                                ` : `<span style="margin-right:auto;"></span>`}
                                ${q.type === "choice" ? `
                                    <label class="fm-toggle-label">
                                        <input type="checkbox" data-fm-q-toggle="multiSelect" data-idx="${i}" ${q.multiSelect ? "checked" : ""}>
                                        <span>Více odpovědí</span>
                                    </label>
                                ` : ""}
                                ${q.type === "text" ? `
                                    <label class="fm-toggle-label">
                                        <input type="checkbox" data-fm-q-toggle="longAnswer" data-idx="${i}" ${q.longAnswer ? "checked" : ""}>
                                        <span>Dlouhá odpověď</span>
                                    </label>
                                ` : ""}
                                <label class="fm-toggle-label">
                                    <input type="checkbox" data-fm-q-toggle="showSubtitle" data-idx="${i}" ${q.showSubtitle ? "checked" : ""}>
                                    <span>Podtitulek</span>
                                </label>
                                <label class="fm-toggle-label">
                                    <input type="checkbox" data-fm-q-toggle="required" data-idx="${i}" ${q.required ? "checked" : ""}>
                                    <span>Povinné</span>
                                </label>
                            </div>
                        ` : ""}
                    </div>
                `;
            }).join("");
        },

        renderEditorQuestionBody(q, i, isActive) {
            const s = this.state;
            if (q.type === "choice") {
                const opts = q.options || [];
                const correct = q.correctOptions || [];
                if (isActive) {
                    return `
                        <div class="fm-q-opts-list">
                            ${opts.map((opt, oi) => `
                                <div class="fm-q-opt-edit-row">
                                    <span class="fm-q-opt-marker ${q.multiSelect ? "square" : ""}"></span>
                                    <input type="text" class="fm-q-opt-input" data-fm-opt-edit="${i}:${oi}" value="${escapeHtml(opt)}">
                                    ${s.isQuiz ? `
                                        <button type="button" class="fm-q-opt-check-btn ${correct.includes(oi) ? "is-correct" : ""}" data-fm-opt-correct="${i}:${oi}" title="Označit jako správnou odpověď">
                                            ${ICONS.check} ${correct.includes(oi) ? "Správná" : "Označit"}
                                        </button>
                                    ` : ""}
                                    ${opts.length > 1 ? `<button type="button" class="fm-q-icon-btn danger" data-fm-opt-del="${i}:${oi}" title="Odstranit možnost">${ICONS.close}</button>` : ""}
                                </div>
                            `).join("")}
                            <button type="button" class="fm-q-add-opt-btn" data-fm-opt-add="${i}">+ Přidat možnost</button>
                        </div>
                    `;
                }
                return `
                    <div class="fm-q-opts-list">
                        ${opts.map((opt, oi) => `
                            <div class="fm-q-static-opt">
                                <span class="fm-q-opt-marker ${q.multiSelect ? "square" : ""}"></span>
                                <span>${escapeHtml(opt)}</span>
                                ${s.isQuiz && correct.includes(oi) ? `<span style="color:#107c10; font-size:11px; font-weight:600;">✓ Správná</span>` : ""}
                            </div>
                        `).join("")}
                    </div>
                `;
            }
            if (q.type === "text") {
                return `<div class="fm-q-preview-box">${q.longAnswer ? "Zadejte podrobnou odpověď (více řádků)..." : "Zadejte svou odpověď"}</div>`;
            }
            if (q.type === "rating") {
                const lv = Number(q.levels) || 5;
                return `
                    <div class="fm-rating-row">
                        ${Array.from({ length: lv }, (_, k) => `<span class="fm-rating-star" aria-hidden="true">☆</span>`).join("")}
                    </div>
                    ${isActive ? `
                        <div style="margin:6px 0 0 24px; font-size:12px; color:#616161; display:flex; align-items:center; gap:8px;">
                            <span>Úrovně:</span>
                            <select data-fm-rating-levels="${i}" style="border:1px solid #d1d1d1; border-radius:4px; padding:2px 6px;">
                                ${[2,3,4,5,6,7,8,9,10].map(n => `<option value="${n}" ${lv === n ? "selected" : ""}>${n}</option>`).join("")}
                            </select>
                        </div>
                    ` : ""}
                `;
            }
            if (q.type === "date") {
                return `<div class="fm-q-preview-box" style="display:flex; justify-content:space-between; max-width:260px;"><span>Zadejte datum (d. M. yyyy)</span>${ICONS.date}</div>`;
            }
            if (q.type === "ranking") {
                const opts = q.options || [];
                return `
                    <div class="fm-q-opts-list">
                        ${opts.map((opt, oi) => `
                            <div class="fm-q-opt-edit-row">
                                <span class="fm-resp-rank-num">${oi + 1}</span>
                                ${isActive
                                    ? `<input type="text" class="fm-q-opt-input" data-fm-opt-edit="${i}:${oi}" value="${escapeHtml(opt)}">
                                       ${opts.length > 2 ? `<button type="button" class="fm-q-icon-btn danger" data-fm-opt-del="${i}:${oi}">${ICONS.close}</button>` : ""}`
                                    : `<span style="font-size:13px;">${escapeHtml(opt)}</span>`
                                }
                            </div>
                        `).join("")}
                        ${isActive ? `<button type="button" class="fm-q-add-opt-btn" data-fm-opt-add="${i}">+ Přidat možnost</button>` : ""}
                    </div>
                `;
            }
            if (q.type === "likert") {
                const cols = q.columns || [];
                const rows = q.rows || [];
                return `
                    <table class="fm-likert-table">
                        <thead>
                            <tr><th></th>${cols.map(c => `<th>${escapeHtml(c)}</th>`).join("")}</tr>
                        </thead>
                        <tbody>
                            ${rows.map(r => `<tr><td>${escapeHtml(r)}</td>${cols.map(() => `<td><span class="fm-q-opt-marker"></span></td>`).join("")}</tr>`).join("")}
                        </tbody>
                    </table>
                `;
            }
            if (q.type === "upload") {
                return `<div class="fm-q-preview-box" style="display:inline-flex; align-items:center; gap:8px; color:#036c70; border-color:#036c70; background:#f0fafa;">${ICONS.upload} Nahrát soubor</div>`;
            }
            if (q.type === "nps") {
                return `
                    <div class="fm-nps-scale">
                        ${Array.from({ length: 11 }, (_, n) => `<span class="fm-nps-btn" style="display:inline-flex;align-items:center;justify-content:center;cursor:default;">${n}</span>`).join("")}
                    </div>
                    <div class="fm-nps-labels">
                        <span>0 – ${escapeHtml(q.minLabel || "Vůbec nepravděpodobné")}</span>
                        <span>10 – ${escapeHtml(q.maxLabel || "Velmi pravděpodobné")}</span>
                    </div>
                `;
            }
            return "";
        },

        renderSettingsDrawer() {
            const s = this.state;
            const st = s.settings;
            const isAnyone = st.audience === "anyone";
            return `
                <aside class="fm-drawer ${s.urlBannerVisible ? "with-banner" : ""}" data-fm-stop aria-label="Nastavení formuláře">
                    <div class="fm-drawer-header">
                        <span>Nastavení</span>
                        <button type="button" class="fm-drawer-close" data-fm-action="close_drawers" title="Zavřít">${ICONS.close}</button>
                    </div>
                    <div class="fm-drawer-body">
                        ${s.isQuiz ? `
                            <div class="fm-settings-card">
                                <div class="fm-settings-card-title">Možnosti pro kvíz</div>
                                <label class="fm-settings-row">
                                    <input type="checkbox" data-fm-setting="autoShowResults" ${st.autoShowResults ? "checked" : ""}>
                                    <span>Automaticky zobrazit výsledky respondentům</span>
                                </label>
                            </div>
                        ` : ""}

                        <div class="fm-settings-card">
                            <div class="fm-settings-card-title">Kdo může vyplnit tento formulář</div>
                            <label class="fm-settings-row">
                                <input type="radio" name="fm_audience" value="anyone" data-fm-setting="audience" ${st.audience === "anyone" ? "checked" : ""}>
                                <span>Odpovědět může kdokoli</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="radio" name="fm_audience" value="org" data-fm-setting="audience" ${st.audience === "org" ? "checked" : ""}>
                                <span>Reagovat mohou pouze lidé v ${escapeHtml(ORG_NAME)}</span>
                            </label>
                            <div class="fm-settings-helper">Vyžaduje se přihlášení, aby se ověřil přístup v ${escapeHtml(ORG_NAME)}.</div>
                            <div class="fm-settings-indent">
                                <label class="fm-settings-row ${isAnyone ? "disabled" : ""}">
                                    <input type="checkbox" data-fm-setting="recordName" ${st.recordName ? "checked" : ""} ${isAnyone ? "disabled" : ""}>
                                    <span>Zaznamenat jméno</span>
                                </label>
                                <label class="fm-settings-row ${isAnyone ? "disabled" : ""}">
                                    <input type="checkbox" data-fm-setting="oneResponsePerPerson" ${st.oneResponsePerPerson ? "checked" : ""} ${isAnyone ? "disabled" : ""}>
                                    <span>Jedna odpověď na osobu</span>
                                </label>
                            </div>
                            <label class="fm-settings-row">
                                <input type="radio" name="fm_audience" value="specific" data-fm-setting="audience" ${st.audience === "specific" ? "checked" : ""}>
                                <span>Konkrétní lidé v ${escapeHtml(ORG_NAME)} mohou reagovat</span>
                            </label>
                            ${st.audience === "specific" ? `
                                <div class="fm-settings-sub-input">
                                    <input type="text" data-fm-setting-text="specificPeople" value="${escapeHtml(st.specificPeople)}" placeholder="Zadejte jméno, skupinu nebo e-mail">
                                </div>
                            ` : ""}
                        </div>

                        <div class="fm-settings-card">
                            <div class="fm-settings-card-title">Možnosti pro odpovědi</div>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="acceptResponses" ${st.acceptResponses ? "checked" : ""}>
                                <span>Přijímat odpovědi</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hasStartDate" ${st.hasStartDate ? "checked" : ""}>
                                <span>Počáteční datum</span>
                            </label>
                            ${st.hasStartDate ? `
                                <div class="fm-settings-sub-input">
                                    <input type="datetime-local" data-fm-setting-text="startDate" value="${escapeHtml(st.startDate)}">
                                </div>
                            ` : ""}
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hasEndDate" ${st.hasEndDate ? "checked" : ""}>
                                <span>Koncové datum</span>
                            </label>
                            ${st.hasEndDate ? `
                                <div class="fm-settings-sub-input">
                                    <input type="datetime-local" data-fm-setting-text="endDate" value="${escapeHtml(st.endDate)}">
                                </div>
                            ` : ""}
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hasDuration" ${st.hasDuration ? "checked" : ""}>
                                <span>Nastavit dobu trvání</span>
                                <span class="fm-settings-info-dot" title="Časový limit v minutách od spuštění formuláře">i</span>
                            </label>
                            ${st.hasDuration ? `
                                <div class="fm-settings-sub-input">
                                    <input type="number" min="1" max="300" data-fm-setting-text="durationMinutes" value="${escapeHtml(st.durationMinutes)}" placeholder="Minuty">
                                </div>
                            ` : ""}
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="shuffleQuestions" ${st.shuffleQuestions ? "checked" : ""}>
                                <span>Náhodné pořadí otázek</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hideQuestionNumbers" ${st.hideQuestionNumbers ? "checked" : ""}>
                                <span>Zakázat číslo otázky pro respondenty</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="showProgressBar" ${st.showProgressBar ? "checked" : ""}>
                                <span>Zobrazit indikátor průběhu</span>
                                <span class="fm-settings-info-dot" title="Ukazuje respondentovi postup vyplňováním">i</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hideSubmitAnother" ${st.hideSubmitAnother ? "checked" : ""}>
                                <span>Skrýt <strong>Odeslat další odpověď</strong></span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="hasCustomThankYou" ${st.hasCustomThankYou ? "checked" : ""}>
                                <span>Přizpůsobit zprávu s poděkováním</span>
                            </label>
                            ${st.hasCustomThankYou ? `
                                <div class="fm-settings-sub-input">
                                    <textarea rows="2" data-fm-setting-text="customThankYou" placeholder="Napište vlastní text poděkování...">${escapeHtml(st.customThankYou)}</textarea>
                                </div>
                            ` : ""}
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="saveResponses" ${st.saveResponses ? "checked" : ""}>
                                <span>Povolit respondentům ukládat odpovědi</span>
                            </label>
                            <div class="fm-settings-indent">
                                <label class="fm-settings-row ${!st.saveResponses ? "disabled" : ""}">
                                    <input type="checkbox" data-fm-setting="editResponses" ${st.editResponses ? "checked" : ""} ${!st.saveResponses ? "disabled" : ""}>
                                    <span>Povolit respondentům upravovat odpovědi</span>
                                </label>
                            </div>
                        </div>

                        <div class="fm-settings-card">
                            <div class="fm-settings-card-title">Potvrzení o odpovědi</div>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="allowReceipt" ${st.allowReceipt ? "checked" : ""}>
                                <span>Povolit příjem odpovědí po odeslání</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="emailNotification" ${st.emailNotification ? "checked" : ""}>
                                <span>Dostávat e-mailové oznámení o každé odpovědi</span>
                            </label>
                            <label class="fm-settings-row">
                                <input type="checkbox" data-fm-setting="smartEmails" ${st.smartEmails ? "checked" : ""}>
                                <span>Dostávat e-maily s inteligentními upozorněními ke sledování stavu odpovědí</span>
                                <span class="fm-settings-info-dot" title="Chytré připomínky stavu sběru">i</span>
                            </label>
                        </div>
                    </div>
                </aside>
            `;
        },

        renderStyleDrawer() {
            const s = this.state;
            return `
                <aside class="fm-drawer ${s.urlBannerVisible ? "with-banner" : ""}" data-fm-stop aria-label="Styl formuláře">
                    <div class="fm-drawer-header">
                        <span>Styl</span>
                        <button type="button" class="fm-drawer-close" data-fm-action="close_drawers" title="Zavřít">${ICONS.close}</button>
                    </div>
                    <div class="fm-drawer-body">
                        <div style="font-size:12.5px; font-weight:600; color:#242424;">Motivy</div>
                        <div class="fm-theme-grid">
                            ${THEMES.map(t => `
                                <button type="button" class="fm-theme-swatch ${s.theme === t.id ? "active" : ""}" data-fm-theme="${t.id}">
                                    <div class="fm-theme-swatch-preview" style="background:${t.css};">
                                        <div class="fm-theme-swatch-mini-card" style="border-top:3px solid ${t.accent};"></div>
                                    </div>
                                    <div class="fm-theme-swatch-name">${escapeHtml(t.name)}</div>
                                </button>
                            `).join("")}
                        </div>
                        <div class="fm-settings-card" style="margin-top:8px;">
                            <div class="fm-settings-card-title">Rozložení</div>
                            <div style="font-size:12px; color:#616161;">Vybraný motiv se okamžitě projeví v editoru i v zobrazení pro respondenty.</div>
                        </div>
                    </div>
                </aside>
            `;
        },

        renderShareModal() {
            const s = this.state;
            const st = s.settings;
            const isAnyone = st.audience === "anyone";
            const shareUrl = this.getShareUrl();
            const embedSnippet = `<iframe width="${s.embedWidth}" height="${s.embedHeight}" src="${shareUrl}&embed=true" frameborder="0" marginwidth="0" marginheight="0" style="border: none; max-width:100%; max-height:100vh" allowfullscreen webkitallowfullscreen mozallowfullscreen msallowfullscreen> </iframe>`;

            let chHint = "Vyberte alespoň jeden kanál pro odeslání pozvánky.";
            if (s.shareOutlook && s.shareTeams) chHint = "Pozvánka se odešle přes Outlook a Teams.";
            else if (s.shareOutlook) chHint = "Pozvánka se odešle přes kanál Outlook.";
            else if (s.shareTeams) chHint = "Pozvánka se odešle přes kanál Teams (zpráva).";

            return `
                <div class="fm-modal-overlay" data-fm-action="close_share">
                    <div class="fm-share-modal" data-fm-stop role="dialog" aria-modal="true" aria-label="Poslat a shromáždit odpovědi">
                        <div class="fm-share-header">
                            <h2>Poslat a shromáždit odpovědi</h2>
                            <button type="button" class="fm-drawer-close" data-fm-action="close_share" title="Zavřít">${ICONS.close}</button>
                        </div>
                        <div class="fm-share-body">
                            <div class="fm-share-left">
                                <label class="fm-settings-row">
                                    <input type="radio" name="fm_share_aud" value="anyone" data-fm-share-aud="anyone" ${st.audience === "anyone" ? "checked" : ""}>
                                    <span>Odpovědět může kdokoli</span>
                                </label>
                                <label class="fm-settings-row">
                                    <input type="radio" name="fm_share_aud" value="org" data-fm-share-aud="org" ${st.audience === "org" ? "checked" : ""}>
                                    <span>Reagovat mohou pouze lidé v ${escapeHtml(ORG_NAME)}</span>
                                </label>
                                <div class="fm-settings-helper">Vyžaduje se přihlášení, aby se ověřil přístup v ${escapeHtml(ORG_NAME)}.</div>
                                <div class="fm-settings-indent">
                                    <label class="fm-settings-row ${isAnyone ? "disabled" : ""}">
                                        <input type="checkbox" data-fm-setting="recordName" ${st.recordName ? "checked" : ""} ${isAnyone ? "disabled" : ""}>
                                        <span>Zaznamenat jméno</span>
                                    </label>
                                    <label class="fm-settings-row ${isAnyone ? "disabled" : ""}">
                                        <input type="checkbox" data-fm-setting="oneResponsePerPerson" ${st.oneResponsePerPerson ? "checked" : ""} ${isAnyone ? "disabled" : ""}>
                                        <span>Jedna odpověď na osobu</span>
                                    </label>
                                </div>
                                <label class="fm-settings-row">
                                    <input type="radio" name="fm_share_aud" value="specific" data-fm-share-aud="specific" ${st.audience === "specific" ? "checked" : ""}>
                                    <span>Konkrétní lidé v ${escapeHtml(ORG_NAME)} mohou reagovat</span>
                                </label>

                                ${s.shareTipVisible ? `
                                    <div class="fm-teams-tip">
                                        <button type="button" class="fm-teams-tip-close" data-fm-action="dismiss_teams_tip" title="Zavřít">${ICONS.close}</button>
                                        <div class="fm-teams-tip-title">⚡ Přidat kanál Teams</div>
                                        <div class="fm-teams-tip-text">Přidejte kanál Teams a okamžitě informujte své posluchače o svém nejnovějším formuláři.</div>
                                    </div>
                                ` : ""}
                                <button type="button" class="fm-feedback-chip" data-fm-action="feedback_stub">💬 Váš názor</button>
                            </div>

                            <div class="fm-share-right">
                                <div class="fm-share-url-row">
                                    <div class="fm-share-url-input-wrap">
                                        <span style="color:#616161; display:inline-flex;">${ICONS.link}</span>
                                        <input type="text" id="fm-share-url-field" value="${escapeHtml(shareUrl)}" readonly aria-label="Odkaz na formulář">
                                    </div>
                                    <label class="fm-shorten-label">
                                        <input type="checkbox" id="fm-chk-shorten" ${s.shareShortened ? "checked" : ""}>
                                        <span>Zkrácení adresy URL</span>
                                    </label>
                                    <button type="button" class="fm-copy-link-btn ${s.shareCopied ? "copied" : ""}" data-fm-share-action="copy_link">
                                        ${s.shareCopied ? "✓ Zkopírováno" : "Kopírovat odkaz"}
                                    </button>
                                </div>

                                <div class="fm-share-channel-tabs" role="tablist">
                                    <button type="button" class="fm-share-tab-btn ${s.shareTab === "invite" ? "active" : ""}" data-fm-share-tab="invite" title="Pozvánka">${ICONS.invite}</button>
                                    <button type="button" class="fm-share-tab-btn ${s.shareTab === "qr" ? "active" : ""}" data-fm-share-tab="qr" title="QR kód">${ICONS.qr}</button>
                                    <button type="button" class="fm-share-tab-btn ${s.shareTab === "embed" ? "active" : ""}" data-fm-share-tab="embed" title="Vložit kód">${ICONS.embed}</button>
                                </div>

                                ${s.shareTab === "invite" ? `
                                    <div class="fm-invite-panel">
                                        <input type="text" class="fm-invite-to-input" id="fm-invite-to" value="${escapeHtml(s.shareInviteTo)}" placeholder="Do: Jméno osoby, skupina teams nebo kanál...">
                                        <div class="fm-invite-preview">
                                            <div class="fm-avatar">${escapeHtml(CURRENT_USER_INITIALS)}</div>
                                            <div class="fm-invite-sub">Zveme vás k účasti na:</div>
                                            <div class="fm-invite-title">${escapeHtml(s.formTitle)}</div>
                                            <textarea class="fm-invite-msg" id="fm-invite-msg" rows="3">${escapeHtml(s.shareInviteMsg)}</textarea>
                                            <button type="button" class="fm-invite-start-btn" data-fm-action="preview_from_share">Začít hned ↗</button>
                                        </div>
                                        <div class="fm-invite-footer">
                                            <div class="fm-invite-channels">
                                                <div class="fm-invite-ch-row">
                                                    <label class="fm-invite-ch-label">
                                                        <input type="checkbox" id="fm-chk-outlook" ${s.shareOutlook ? "checked" : ""}>
                                                        ${ICONS.outlookBadge} Outlook
                                                    </label>
                                                    <label class="fm-invite-ch-label">
                                                        <input type="checkbox" id="fm-chk-teams" ${s.shareTeams ? "checked" : ""}>
                                                        ${ICONS.teamsBadge} Teams <span style="color:#616161; font-weight:400;">(Pouze zpráva)</span>
                                                    </label>
                                                </div>
                                                <div class="fm-invite-hint">${escapeHtml(chHint)}</div>
                                            </div>
                                            <button type="button" class="fm-btn-teal" data-fm-share-action="send_invite">Poslat</button>
                                        </div>
                                    </div>
                                ` : s.shareTab === "qr" ? `
                                    <div class="fm-qr-panel">
                                        <div class="fm-qr-frame">${generateQrSvg(shareUrl, 168)}</div>
                                        <div style="font-size:12.5px; font-weight:600; color:#242424; text-align:center;">${escapeHtml(s.formTitle)}</div>
                                        <div style="font-size:11.5px; color:#616161; text-align:center; max-width:290px;">Respondenti mohou tento kód naskenovat fotoaparátem telefonu a formulář okamžitě vyplnit.</div>
                                        <button type="button" class="fm-btn-teal" data-fm-share-action="download_qr">Stáhnout</button>
                                    </div>
                                ` : `
                                    <div class="fm-embed-panel">
                                        <div style="font-size:13px; font-weight:600; color:#242424;">Vložit formulář na webovou stránku</div>
                                        <div style="font-size:11.5px; color:#616161;">Zkopírujte tento HTML kód do své stránky SharePoint nebo intranetu.</div>
                                        <textarea class="fm-embed-code" readonly id="fm-embed-textarea">${escapeHtml(embedSnippet)}</textarea>
                                        <div class="fm-embed-dims">
                                            <label>Šířka: <input type="text" id="fm-embed-w" value="${escapeHtml(s.embedWidth)}"></label>
                                            <label>Výška: <input type="text" id="fm-embed-h" value="${escapeHtml(s.embedHeight)}"></label>
                                        </div>
                                        <div style="display:flex; justify-content:flex-end; margin-top:auto;">
                                            <button type="button" class="fm-btn-teal" data-fm-share-action="copy_embed">Kopírovat</button>
                                        </div>
                                    </div>
                                `}
                            </div>
                        </div>
                    </div>
                </div>
            `;
        },

        renderResponses() {
            const s = this.state;
            const themeClass = `fm-theme-${s.theme || "mint"}`;
            const total = s.responsesList.length;
            const barColors = ["#036c70", "#2563eb", "#7c3aed", "#d97706", "#059669"];

            return `
                <div class="fm-editor-shell">
                    <div class="fm-editor-canvas ${themeClass}">
                        ${createWaveBackdropSvg(s.theme)}
                        ${this.renderEditorToolbar()}

                        <div class="fm-resp-wrap">
                            <div class="fm-resp-top-card">
                                <div class="fm-resp-header">
                                    <h2 class="fm-resp-title">${escapeHtml(s.formTitle)} – Souhrn odpovědí</h2>
                                    <button type="button" class="fm-pill-btn fm-pill-outline" data-fm-action="back_from_responses">← Zpět na otázky</button>
                                </div>
                                <div class="fm-resp-kpis">
                                    <div class="fm-kpi-box">
                                        <span class="fm-kpi-label">Odpovědi</span>
                                        <span class="fm-kpi-val">${total}</span>
                                    </div>
                                    <div class="fm-kpi-box">
                                        <span class="fm-kpi-label">Průměrný čas k dokončení</span>
                                        <span class="fm-kpi-val">${total > 0 ? "01:42" : "–"}</span>
                                    </div>
                                    <div class="fm-kpi-box">
                                        <span class="fm-kpi-label">Stav</span>
                                        <span class="fm-kpi-val is-active">${s.settings.acceptResponses ? "Aktivní" : "Uzavřeno"}</span>
                                    </div>
                                </div>
                                <div class="fm-resp-actions">
                                    <button type="button" class="fm-excel-btn" data-fm-action="export_excel">${ICONS.excel} Otevřít výsledky v Excelu</button>
                                    <button type="button" class="fm-pill-btn fm-pill-subtle" data-fm-action="print_stub">${ICONS.doc} Vytisknout souhrn</button>
                                </div>
                            </div>

                            ${total === 0 ? `
                                <div class="fm-resp-q-card" style="text-align:center; padding:36px 24px; color:#616161;">
                                    <div style="font-size:15px; font-weight:600; color:#242424; margin-bottom:6px;">Zatím nejsou žádné odpovědi</div>
                                    <div>Nasdílejte odkaz pomocí tlačítka „Shromažďovat odpovědi“, aby se zde zobrazily grafy výsledků.</div>
                                </div>
                            ` : s.questions.filter(q => q.type !== "section").map((q, qi) => this.renderResponseQuestionCard(q, qi, barColors)).join("")}
                        </div>
                    </div>
                </div>
            `;
        },

        renderResponseQuestionCard(q, qi, barColors) {
            const list = this.state.responsesList;
            const total = list.length;

            if (q.type === "choice") {
                const counts = (q.options || []).map(opt => {
                    const c = list.filter(r => {
                        const v = r.answers[q.id];
                        return Array.isArray(v) ? v.includes(opt) : v === opt;
                    }).length;
                    return { label: opt, count: c, pct: total ? Math.round((c / total) * 100) : 0 };
                });
                return `
                    <div class="fm-resp-q-card">
                        <div class="fm-resp-q-title">${qi + 1}. ${escapeHtml(q.title)}</div>
                        <div class="fm-resp-q-sub">${total} odpovědí</div>
                        ${counts.map((item, idx) => `
                            <div class="fm-bar-row">
                                <div class="fm-bar-meta">
                                    <span>${escapeHtml(item.label)}</span>
                                    <span><strong>${item.count}</strong> (${item.pct} %)</span>
                                </div>
                                <div class="fm-bar-track">
                                    <div class="fm-bar-fill" style="width:${item.pct}%; background:${barColors[idx % barColors.length]};"></div>
                                </div>
                            </div>
                        `).join("")}
                    </div>
                `;
            }
            if (q.type === "rating") {
                const vals = list.map(r => Number(r.answers[q.id]) || 0).filter(v => v > 0);
                const avg = vals.length ? (vals.reduce((a, b) => a + b, 0) / vals.length).toFixed(1) : "–";
                return `
                    <div class="fm-resp-q-card">
                        <div class="fm-resp-q-title">${qi + 1}. ${escapeHtml(q.title)}</div>
                        <div class="fm-resp-q-sub">${vals.length} odpovědí</div>
                        <div style="font-size:28px; font-weight:700; color:#036c70;">${avg} <span style="font-size:16px; color:#616161; font-weight:400;">/ ${Number(q.levels) || 5} průměrné hodnocení</span></div>
                    </div>
                `;
            }
            if (q.type === "nps") {
                const vals = list.map(r => Number(r.answers[q.id])).filter(v => !isNaN(v));
                const promoters = vals.filter(v => v >= 9).length;
                const passives = vals.filter(v => v >= 7 && v <= 8).length;
                const detractors = vals.filter(v => v <= 6).length;
                const nps = vals.length ? Math.round(((promoters - detractors) / vals.length) * 100) : 0;
                const pct = n => vals.length ? Math.round((n / vals.length) * 100) : 0;
                return `
                    <div class="fm-resp-q-card">
                        <div class="fm-resp-q-title">${qi + 1}. ${escapeHtml(q.title)}</div>
                        <div class="fm-resp-q-sub">NPS skóre: <strong style="color:#036c70;">${nps}</strong></div>
                        <div class="fm-bar-row"><div class="fm-bar-meta"><span>Příznivci (9–10)</span><span>${promoters} (${pct(promoters)} %)</span></div><div class="fm-bar-track"><div class="fm-bar-fill" style="width:${pct(promoters)}%; background:#059669;"></div></div></div>
                        <div class="fm-bar-row"><div class="fm-bar-meta"><span>Pasivní (7–8)</span><span>${passives} (${pct(passives)} %)</span></div><div class="fm-bar-track"><div class="fm-bar-fill" style="width:${pct(passives)}%; background:#d97706;"></div></div></div>
                        <div class="fm-bar-row"><div class="fm-bar-meta"><span>Kritici (0–6)</span><span>${detractors} (${pct(detractors)} %)</span></div><div class="fm-bar-track"><div class="fm-bar-fill" style="width:${pct(detractors)}%; background:#dc2626;"></div></div></div>
                    </div>
                `;
            }
            const texts = list.map(r => r.answers[q.id]).filter(Boolean);
            return `
                <div class="fm-resp-q-card">
                    <div class="fm-resp-q-title">${qi + 1}. ${escapeHtml(q.title)}</div>
                    <div class="fm-resp-q-sub">${texts.length} odpovědí</div>
                    <div class="fm-text-resp-list">
                        ${texts.slice(0, 5).map(t => `<div class="fm-text-resp-item">${escapeHtml(Array.isArray(t) ? t.join(" → ") : t)}</div>`).join("")}
                    </div>
                </div>
            `;
        },

        renderRespondent() {
            const s = this.state;
            const themeClass = `fm-theme-${s.theme || "wave"}`;
            const isMobile = s.previewFrom && s.previewDevice === "mobile";
            const nonSectionQuestions = s.questions.filter(q => q.type !== "section");
            const answeredCount = nonSectionQuestions.filter(q => this.isQuestionAnswered(q)).length;
            const progressPct = nonSectionQuestions.length ? Math.round((answeredCount / nonSectionQuestions.length) * 100) : 0;

            const sheetHtml = `
                <div class="fm-resp-sheet">
                    ${s.submitted ? this.renderThankYou() : `
                        <div class="fm-resp-hero">
                            <button type="button" class="fm-resp-more-btn" data-fm-action="toggle_resp_more" title="Další možnosti">${ICONS.more}</button>
                            ${s.respMoreMenuOpen ? `
                                <div class="fm-resp-more-menu" data-fm-stop>
                                    <button type="button" class="fm-ctx-item" data-fm-action="clear_respondent_form">Vymazat formulář</button>
                                    <button type="button" class="fm-ctx-item" data-fm-action="reader_stub">Povolit imerzivní čtečku</button>
                                </div>
                            ` : ""}
                            <h1>${escapeHtml(s.formTitle)}</h1>
                            ${s.formDesc ? `<div class="fm-resp-desc">${escapeHtml(s.formDesc)}</div>` : ""}
                            ${s.settings.recordName && s.settings.audience !== "anyone" ? `
                                <div class="fm-resp-greeting">Ahoj, Jano. Když tento formulář odešlete, vlastník uvidí vaše jméno a e-mailovou adresu.</div>
                            ` : ""}
                        </div>

                        ${s.settings.showProgressBar && nonSectionQuestions.length > 0 ? `
                            <div class="fm-resp-progress-wrap">
                                <span>Postup: ${answeredCount} / ${nonSectionQuestions.length}</span>
                                <div class="fm-resp-progress-track"><div class="fm-resp-progress-fill" style="width:${progressPct}%;"></div></div>
                            </div>
                        ` : ""}

                        <div class="fm-resp-questions">
                            ${this.renderRespondentQuestions()}
                        </div>

                        <div class="fm-resp-submit-area">
                            <button type="button" class="fm-resp-submit-btn" id="fm-btn-submit-quiz">Odeslat</button>
                        </div>
                    `}

                    <footer class="fm-resp-footer">
                        <div class="fm-ms365-brand">${ICONS.msLogo} <span>Microsoft 365</span></div>
                        <div>Tento obsah vytvořil vlastník formuláře. Data, která odešlete, se pošlou vlastníkovi formuláře. Společnost Microsoft nezodpovídá za postupy svých zákazníků týkající se ochrany osobních údajů nebo zabezpečení, a to včetně postupů vlastníka tohoto formuláře. Nikdy neprozrazujte své heslo.</div>
                        <div style="margin-top:4px;"><strong>Microsoft Forms</strong> | Průzkumy, kvízy a hlasování využívající AI <button type="button" class="fm-footer-link-btn" data-fm-action="create_own_from_footer">Vytvořit vlastní formulář</button></div>
                        <div style="margin-top:2px;"><button type="button" class="fm-footer-link-btn" data-fm-action="privacy_stub">Ochrana osobních údajů a soubory cookie</button> | <button type="button" class="fm-footer-link-btn" data-fm-action="terms_stub">Podmínky použití</button></div>
                    </footer>
                </div>
            `;

            return `
                <div class="fm-respondent-bg ${themeClass}">
                    ${createWaveBackdropSvg(s.theme)}
                    ${isMobile ? `<div class="fm-mobile-frame"><div class="fm-mobile-notch"></div>${sheetHtml}</div>` : sheetHtml}
                </div>
            `;
        },

        renderRespondentQuestions() {
            const s = this.state;
            let qNum = 0;
            return s.questions.map(q => {
                if (q.type === "section") {
                    return `
                        <div style="border-top:2px solid var(--fm-accent); padding-top:12px;">
                            <div style="font-size:17px; font-weight:600; color:#242424;">${escapeHtml(q.title)}</div>
                            ${q.subtitle ? `<div style="font-size:12.5px; color:#616161; margin-top:4px;">${escapeHtml(q.subtitle)}</div>` : ""}
                        </div>
                    `;
                }
                qNum++;
                const err = s.validationErrors[q.id];
                const ans = s.answers[q.id];
                const numPrefix = s.settings.hideQuestionNumbers ? "" : `${qNum}. `;

                return `
                    <div class="fm-resp-q ${err ? "has-error" : ""}">
                        <div class="fm-resp-q-title">
                            ${numPrefix}${escapeHtml(q.title)}${q.required ? `<span class="fm-q-req-star">*</span>` : ""}
                            ${s.isQuiz && Number(q.points) > 0 ? `<span style="font-size:11.5px; color:#616161; font-weight:400; margin-left:6px;">(${Number(q.points)} b.)</span>` : ""}
                        </div>
                        ${q.subtitle ? `<div class="fm-resp-q-subtitle">${escapeHtml(q.subtitle)}</div>` : ""}
                        ${this.renderRespondentInput(q, ans)}
                        ${err ? `<div class="fm-resp-err-msg">Tato otázka je povinná.</div>` : ""}
                    </div>
                `;
            }).join("");
        },

        renderRespondentInput(q, ans) {
            if (q.type === "choice") {
                const opts = q.options || [];
                return `
                    <div class="fm-resp-options">
                        ${opts.map((opt, oi) => {
                            const checked = q.multiSelect
                                ? Array.isArray(ans) && ans.includes(opt)
                                : ans === opt;
                            return `
                                <label class="fm-resp-opt-label">
                                    <input type="${q.multiSelect ? "checkbox" : "radio"}" name="fm_resp_q_${q.id}" value="${escapeHtml(opt)}" data-fm-ans-qid="${q.id}" data-fm-ans-multi="${q.multiSelect ? "1" : "0"}" ${checked ? "checked" : ""}>
                                    <span>${escapeHtml(opt)}</span>
                                </label>
                            `;
                        }).join("")}
                    </div>
                `;
            }
            if (q.type === "text") {
                return q.longAnswer
                    ? `<textarea class="fm-resp-text-input" rows="3" data-fm-ans-text="${q.id}" placeholder="Zadejte svou odpověď">${escapeHtml(ans || "")}</textarea>`
                    : `<input type="text" class="fm-resp-text-input" data-fm-ans-text="${q.id}" value="${escapeHtml(ans || "")}" placeholder="Zadejte svou odpověď">`;
            }
            if (q.type === "rating") {
                const lv = Number(q.levels) || 5;
                const val = Number(ans) || 0;
                return `
                    <div class="fm-rating-row" style="margin-left:12px;">
                        ${Array.from({ length: lv }, (_, k) => {
                            const n = k + 1;
                            return `<button type="button" class="fm-rating-star ${n <= val ? "filled" : ""}" data-fm-ans-rating="${q.id}:${n}" title="${n} z ${lv}">${n <= val ? "★" : "☆"}</button>`;
                        }).join("")}
                    </div>
                `;
            }
            if (q.type === "date") {
                return `<input type="date" class="fm-resp-text-input" style="max-width:220px;" data-fm-ans-text="${q.id}" value="${escapeHtml(ans || "")}">`;
            }
            if (q.type === "nps") {
                const hasVal = ans !== undefined && ans !== "";
                return `
                    <div class="fm-nps-scale" style="margin-left:12px;">
                        ${Array.from({ length: 11 }, (_, n) => `
                            <button type="button" class="fm-nps-btn ${hasVal && Number(ans) === n ? "selected" : ""}" data-fm-ans-nps="${q.id}:${n}">${n}</button>
                        `).join("")}
                    </div>
                    <div class="fm-nps-labels" style="margin-left:12px;">
                        <span>0 – ${escapeHtml(q.minLabel || "Vůbec nepravděpodobné")}</span>
                        <span>10 – ${escapeHtml(q.maxLabel || "Velmi pravděpodobné")}</span>
                    </div>
                `;
            }
            if (q.type === "ranking") {
                const list = Array.isArray(ans) && ans.length ? ans : (q.options || []);
                return `
                    <div class="fm-resp-options">
                        ${list.map((item, idx) => `
                            <div class="fm-resp-rank-item">
                                <span class="fm-resp-rank-num">${idx + 1}</span>
                                <span style="flex:1;">${escapeHtml(item)}</span>
                                <button type="button" class="fm-q-icon-btn" data-fm-rank-move="${q.id}:${idx}:up" ${idx === 0 ? "disabled" : ""}>${ICONS.arrowUp}</button>
                                <button type="button" class="fm-q-icon-btn" data-fm-rank-move="${q.id}:${idx}:down" ${idx === list.length - 1 ? "disabled" : ""}>${ICONS.arrowDown}</button>
                            </div>
                        `).join("")}
                    </div>
                `;
            }
            if (q.type === "likert") {
                const cols = q.columns || [];
                const rows = q.rows || [];
                const map = (ans && typeof ans === "object") ? ans : {};
                return `
                    <table class="fm-likert-table">
                        <thead><tr><th></th>${cols.map(c => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead>
                        <tbody>
                            ${rows.map((r, ri) => `
                                <tr>
                                    <td>${escapeHtml(r)}</td>
                                    ${cols.map((c, ci) => `
                                        <td><input type="radio" name="fm_likert_${q.id}_${ri}" data-fm-ans-likert="${q.id}:${ri}:${ci}" ${map[ri] === ci ? "checked" : ""}></td>
                                    `).join("")}
                                </tr>
                            `).join("")}
                        </tbody>
                    </table>
                `;
            }
            if (q.type === "upload") {
                return `
                    <div style="padding-left:16px;">
                        <button type="button" class="fm-pill-btn fm-pill-outline" data-fm-ans-upload="${q.id}">${ICONS.upload} ${ans ? `Vybráno: ${escapeHtml(ans)}` : "Nahrát soubor"}</button>
                    </div>
                `;
            }
            return "";
        },

        renderThankYou() {
            const s = this.state;
            const customMsg = s.settings.hasCustomThankYou && s.settings.customThankYou.trim()
                ? s.settings.customThankYou.trim()
                : "Vaše odpověď byla odeslána.";

            const quizQs = s.questions.filter(q => q.type === "choice" && Array.isArray(q.correctOptions) && q.correctOptions.length > 0);
            let earned = 0;
            let total = 0;
            quizQs.forEach(q => {
                const pts = Number(q.points) || 1;
                total += pts;
                const correctLabels = q.correctOptions.map(idx => q.options[idx]);
                const userAns = s.answers[q.id];
                const isOk = q.multiSelect
                    ? Array.isArray(userAns) && userAns.length === correctLabels.length && correctLabels.every(l => userAns.includes(l))
                    : correctLabels.includes(userAns);
                if (isOk) earned += pts;
            });

            return `
                <div class="fm-thankyou-card">
                    <div class="fm-ty-icon">${ICONS.check}</div>
                    <h2>Děkujeme!</h2>
                    <p>${escapeHtml(customMsg)}</p>
                    <div class="fm-ty-actions">
                        ${s.isQuiz && quizQs.length > 0 ? `
                            <button type="button" class="fm-btn-teal" data-fm-action="toggle_quiz_results">
                                ${s.showQuizResults ? "Skrýt výsledky" : "Zobrazit výsledky"}
                            </button>
                        ` : ""}
                        ${!s.settings.hideSubmitAnother ? `
                            <button type="button" class="fm-pill-btn fm-pill-outline" data-fm-action="submit_another">Odeslat další odpověď</button>
                        ` : ""}
                    </div>
                </div>
                ${s.showQuizResults && s.isQuiz ? `
                    <div class="fm-quiz-results">
                        <div class="fm-quiz-score-banner">
                            <strong>Výsledek kvízu</strong>
                            <span style="font-size:18px; font-weight:700; color:#036c70;">${earned} / ${total} bodů</span>
                        </div>
                        ${quizQs.map((q, idx) => {
                            const correctLabels = q.correctOptions.map(ci => q.options[ci]);
                            const userAns = s.answers[q.id];
                            const isOk = q.multiSelect
                                ? Array.isArray(userAns) && userAns.length === correctLabels.length && correctLabels.every(l => userAns.includes(l))
                                : correctLabels.includes(userAns);
                            return `
                                <div class="fm-quiz-res-item ${isOk ? "is-correct" : "is-wrong"}">
                                    <div style="display:flex; justify-content:space-between; gap:8px; margin-bottom:6px;">
                                        <strong>${idx + 1}. ${escapeHtml(q.title)}</strong>
                                        <span class="fm-quiz-res-badge ${isOk ? "ok" : "bad"}">${isOk ? "✓ Správně" : "✕ Chybně"}</span>
                                    </div>
                                    <div style="font-size:12.5px; color:#424242;">Vaše odpověď: <strong>${escapeHtml(Array.isArray(userAns) ? userAns.join(", ") : (userAns || "–"))}</strong></div>
                                    ${!isOk ? `<div style="font-size:12.5px; color:#107c10; margin-top:2px;">Správná odpověď: <strong>${escapeHtml(correctLabels.join(", "))}</strong></div>` : ""}
                                </div>
                            `;
                        }).join("")}
                    </div>
                ` : ""}
            `;
        },

        renderContextMenu() {
            const m = this.state.ctxMenu;
            if (!m) return "";
            if (m.kind === "home") {
                const item = this.state.homeForms.find(f => f.id === m.id);
                if (!item) return "";
                return `
                    <div class="fm-ctx-menu" style="left:${m.x}px; top:${m.y}px;" data-fm-stop>
                        <button type="button" class="fm-ctx-item" data-fm-home-ctx-act="open">Otevřít</button>
                        <button type="button" class="fm-ctx-item" data-fm-home-ctx-act="fav">${item.favorite ? "Odebrat z oblíbených" : "Přidat do oblíbených"}</button>
                        <button type="button" class="fm-ctx-item" data-fm-home-ctx-act="dup">Duplikovat</button>
                        <div class="fm-ctx-sep"></div>
                        <button type="button" class="fm-ctx-item danger" data-fm-home-ctx-act="del">Odstranit</button>
                    </div>
                `;
            }
            const q = this.state.questions[m.index];
            if (!q) return "";
            return `
                <div class="fm-ctx-menu" style="left:${m.x}px; top:${m.y}px;" data-fm-stop>
                    <button type="button" class="fm-ctx-item" data-fm-ctx="edit">Upravit</button>
                    <button type="button" class="fm-ctx-item" data-fm-ctx="dup">Duplikovat</button>
                    <button type="button" class="fm-ctx-item" data-fm-ctx="up" ${m.index === 0 ? "disabled" : ""}>Přesunout nahoru</button>
                    <button type="button" class="fm-ctx-item" data-fm-ctx="down" ${m.index >= this.state.questions.length - 1 ? "disabled" : ""}>Přesunout dolů</button>
                    ${q.type !== "section" ? `<button type="button" class="fm-ctx-item" data-fm-ctx="req">${q.required ? "✓ Povinné" : "Povinné"}</button>` : ""}
                    <button type="button" class="fm-ctx-item" data-fm-ctx="branch">Větvení</button>
                    <div class="fm-ctx-sep"></div>
                    <button type="button" class="fm-ctx-item danger" data-fm-ctx="del">Odstranit</button>
                </div>
            `;
        },

        isQuestionAnswered(q) {
            const ans = this.state.answers[q.id];
            if (q.type === "choice") {
                return q.multiSelect ? Array.isArray(ans) && ans.length > 0 : !!ans;
            }
            if (q.type === "text" || q.type === "date" || q.type === "upload") {
                return typeof ans === "string" && ans.trim().length > 0;
            }
            if (q.type === "rating") return Number(ans) > 0;
            if (q.type === "nps") return ans !== undefined && ans !== "";
            if (q.type === "ranking") return true;
            if (q.type === "likert") return ans && typeof ans === "object" && Object.keys(ans).length >= (q.rows?.length || 1);
            return true;
        },

        openFormInEditor(formData, opts) {
            const s = this.state;
            s.formTitle = formData.title || "Formulář bez názvu";
            s.formDesc = formData.description || "";
            s.theme = formData.theme || "mint";
            s.isQuiz = !!formData.isQuiz;
            s.questions = (formData.questions || []).map(q => ({
                ...q,
                options: q.options ? [...q.options] : undefined,
                correctOptions: q.correctOptions ? [...q.correctOptions] : undefined,
                rows: q.rows ? [...q.rows] : undefined,
                columns: q.columns ? [...q.columns] : undefined
            }));
            s.activeQuestionIndex = -1;
            s.quickStartExpanded = opts?.expandQuickStart !== undefined ? opts.expandQuickStart : s.questions.length === 0;
            s.settingsOpen = false;
            s.styleOpen = false;
            s.shareModalOpen = false;
            s.templatesPopoverOpen = false;
            s.savedMenuOpen = false;
            s.moreMenuOpen = false;
            s.ctxMenu = null;
            s.responsesList = createSeededResponsesForQuestions(s.questions, formData.responses || 0);
            s.view = "editor";
            this.render();
        },

        bindEvents() {
            const c = this.container;
            const s = this.state;

            c.querySelectorAll("[data-fm-stop]").forEach(el => {
                el.addEventListener("click", (e) => e.stopPropagation());
            });

            // Clicking outside drawers/menus closes popovers
            c.querySelector("#fm-editor-canvas")?.addEventListener("click", () => {
                if (s.activeQuestionIndex !== -1 || s.templatesPopoverOpen || s.savedMenuOpen || s.moreMenuOpen || s.ctxMenu) {
                    s.activeQuestionIndex = -1;
                    s.templatesPopoverOpen = false;
                    s.savedMenuOpen = false;
                    s.moreMenuOpen = false;
                    s.ctxMenu = null;
                    this.render();
                }
            });

            // Suite bar title live edit
            c.querySelector("#fm-suite-title")?.addEventListener("input", (e) => {
                s.formTitle = e.target.value;
                const ed = c.querySelector("#fm-editor-title");
                if (ed) ed.value = s.formTitle;
            });

            // Editor title & desc live edit (no full re-render to keep focus!)
            c.querySelector("#fm-editor-title")?.addEventListener("input", (e) => {
                s.formTitle = e.target.value;
                const st = c.querySelector("#fm-suite-title");
                if (st) st.value = s.formTitle;
            });
            c.querySelector("#fm-editor-desc")?.addEventListener("input", (e) => {
                s.formDesc = e.target.value;
            });

            // Home live search
            const searchEl = c.querySelector("#fm-home-search");
            if (searchEl) {
                searchEl.addEventListener("input", (e) => {
                    const pos = e.target.selectionStart;
                    s.searchQuery = e.target.value;
                    this.render();
                    const next = c.querySelector("#fm-home-search");
                    if (next) {
                        next.focus();
                        try { next.setSelectionRange(pos, pos); } catch (_) {}
                    }
                });
            }

            // Home tabs & view mode
            c.querySelectorAll("[data-fm-home-tab]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.homeTab = btn.getAttribute("data-fm-home-tab");
                    this.render();
                });
            });
            c.querySelectorAll("[data-fm-view-mode]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.homeViewMode = btn.getAttribute("data-fm-view-mode");
                    this.render();
                });
            });

            // Home templates
            c.querySelectorAll("[data-fm-template]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const tpl = buildPresetTemplate(el.getAttribute("data-fm-template"));
                    this.openFormInEditor({ ...tpl, responses: 0 }, { expandQuickStart: false });
                    this.callbacks?.onInfo?.(`Šablona „${tpl.title}“ byla otevřena v editoru.`);
                });
            });

            // Home cards open + context menu
            c.querySelectorAll("[data-fm-open-home]").forEach(el => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const id = el.getAttribute("data-fm-open-home");
                    const item = s.homeForms.find(f => f.id === id);
                    if (!item) return;
                    this.openFormInEditor(item);
                });
                el.addEventListener("contextmenu", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    s.ctxMenu = { x: e.clientX, y: e.clientY, kind: "home", id: el.getAttribute("data-fm-home-ctx-id") };
                    this.render();
                });
            });
            c.querySelectorAll("[data-fm-card-more]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const r = btn.getBoundingClientRect();
                    s.ctxMenu = { x: r.left, y: r.bottom + 4, kind: "home", id: btn.getAttribute("data-fm-card-more") };
                    this.render();
                });
            });

            // Global action buttons
            c.querySelectorAll("[data-fm-action]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = btn.getAttribute("data-fm-action");
                    s.ctxMenu = null;

                    if (act === "home") {
                        if (s.view === "respondent" && s.isLiveRespondent) return;
                        s.view = "home";
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        s.shareModalOpen = false;
                        s.savedMenuOpen = false;
                        s.moreMenuOpen = false;
                        s.previewFrom = null;
                        this.render();
                    } else if (act === "waffle") {
                        this.callbacks?.onInfo?.("Spouštěč aplikací Microsoft 365 je v této ukázce informativní.");
                    } else if (act === "help") {
                        this.callbacks?.onInfo?.("Tip: Použijte nápovědu u moderátora nebo vyzkoušejte tlačítka v horní liště.");
                    } else if (act === "url_info") {
                        this.callbacks?.onInfo?.("Microsoft Forms nově běží na zabezpečené doméně forms.cloud.microsoft.");
                    } else if (act === "dismiss_banner") {
                        s.urlBannerVisible = false;
                        this.render();
                    } else if (act === "toggle_templates") {
                        s.templatesExpanded = !s.templatesExpanded;
                        this.render();
                    } else if (act === "template_gallery") {
                        this.callbacks?.onInfo?.("Galerie obsahuje 4 ukázkové šablony: Zpětná vazba, Registrace, Průzkum a Kvíz.");
                    } else if (act === "new_form") {
                        this.openFormInEditor({ title: "Formulář bez názvu", description: "", theme: "mint", isQuiz: false, questions: [], responses: 0 }, { expandQuickStart: true });
                    } else if (act === "new_quiz") {
                        this.openFormInEditor({ title: "Kvíz bez názvu", description: "", theme: "violet", isQuiz: true, questions: [], responses: 0 }, { expandQuickStart: true });
                    } else if (act === "open_editor_direct") {
                        this.openFormInEditor({ title: "Formulář bez názvu", description: "", theme: "mint", isQuiz: false, questions: [], responses: 0 }, { expandQuickStart: true });
                    } else if (act === "import") {
                        this.callbacks?.onInfo?.("Rychlý import souborů Word/PDF je v této simulaci vypnutý. Použijte „Nový formulář“.");
                    } else if (act === "toggle_saved_menu") {
                        s.savedMenuOpen = !s.savedMenuOpen;
                        s.moreMenuOpen = false;
                        this.render();
                    } else if (act === "toggle_more") {
                        s.moreMenuOpen = !s.moreMenuOpen;
                        s.savedMenuOpen = false;
                        this.render();
                    } else if (act === "toggle_tpl_popover") {
                        s.templatesPopoverOpen = !s.templatesPopoverOpen;
                        this.render();
                    } else if (act === "toggle_qs") {
                        s.quickStartExpanded = !s.quickStartExpanded;
                        this.render();
                    } else if (act === "settings" || act === "open_settings") {
                        s.settingsOpen = act === "open_settings" ? true : !s.settingsOpen;
                        s.styleOpen = false;
                        s.savedMenuOpen = false;
                        s.moreMenuOpen = false;
                        s.view = "editor";
                        this.render();
                    } else if (act === "style") {
                        s.styleOpen = !s.styleOpen;
                        s.settingsOpen = false;
                        s.moreMenuOpen = false;
                        this.render();
                    } else if (act === "close_drawers") {
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        this.render();
                    } else if (act === "preview" || act === "preview_from_share") {
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        s.shareModalOpen = false;
                        s.previewFrom = "editor";
                        s.previewDevice = "desktop";
                        s.submitted = false;
                        s.showQuizResults = false;
                        s.validationErrors = {};
                        s.view = "respondent";
                        this.render();
                    } else if (act === "back_editor") {
                        s.previewFrom = null;
                        s.view = "editor";
                        s.submitted = false;
                        s.validationErrors = {};
                        this.render();
                    } else if (act === "share") {
                        s.shareModalOpen = true;
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        s.moreMenuOpen = false;
                        this.render();
                    } else if (act === "close_share") {
                        s.shareModalOpen = false;
                        this.render();
                    } else if (act === "dismiss_teams_tip") {
                        s.shareTipVisible = false;
                        this.render();
                    } else if (act === "feedback_stub") {
                        this.callbacks?.onInfo?.("Děkujeme za zpětnou vazbu k simulátoru Microsoft Forms.");
                    } else if (act === "present") {
                        this.callbacks?.onInfo?.("Režim živé prezentace je připraven pro promítání QR kódu a grafů.");
                    } else if (act === "print_stub") {
                        s.moreMenuOpen = false;
                        this.render();
                        this.callbacks?.onInfo?.("Tiskový náhled formuláře byl připraven.");
                    } else if (act === "copy_quick_link") {
                        s.moreMenuOpen = false;
                        this.copyTextQuietly(this.getShareUrl());
                        this.render();
                        this.infoBeforeAction("Odkaz na formulář byl zkopírován do schránky.", { action: "forms_automation", completed: true });
                    } else if (act === "duplicate_current") {
                        s.formTitle = `${s.formTitle} (kopie)`;
                        s.savedMenuOpen = false;
                        this.render();
                        this.callbacks?.onInfo?.("Byla vytvořena kopie formuláře.");
                    } else if (act === "view_responses") {
                        s.settingsOpen = false;
                        s.styleOpen = false;
                        s.shareModalOpen = false;
                        s.moreMenuOpen = false;
                        s.view = "responses";
                        this.render();
                        this.infoBeforeAction(`Otevřeny výsledky dotazníku (${s.responsesList.length} odpovědí).`, { action: "forms_automation", completed: true });
                    } else if (act === "back_from_responses") {
                        s.view = "editor";
                        this.render();
                    } else if (act === "export_excel") {
                        this.infoBeforeAction("Výsledky byly vyexportovány do sešitu Excel (.xlsx).", { action: "forms_automation", completed: true });
                    } else if (act === "toggle_resp_more") {
                        s.respMoreMenuOpen = !s.respMoreMenuOpen;
                        this.render();
                    } else if (act === "clear_respondent_form") {
                        s.answers = {};
                        s.validationErrors = {};
                        s.respMoreMenuOpen = false;
                        this.render();
                        this.callbacks?.onInfo?.("Formulář byl vymazán.");
                    } else if (act === "reader_stub") {
                        s.respMoreMenuOpen = false;
                        this.render();
                        this.callbacks?.onInfo?.("Imerzivní čtečka je v této ukázce pouze simulována.");
                    } else if (act === "toggle_quiz_results") {
                        s.showQuizResults = !s.showQuizResults;
                        this.render();
                    } else if (act === "submit_another") {
                        s.answers = {};
                        s.validationErrors = {};
                        s.submitted = false;
                        s.showQuizResults = false;
                        this.render();
                    } else if (act === "create_own_from_footer") {
                        if (s.isLiveRespondent) {
                            this.callbacks?.onInfo?.("Nejprve prosím dokončete a odešlete tento kvíz.");
                        } else {
                            s.previewFrom = null;
                            s.view = "home";
                            this.render();
                        }
                    } else if (act === "privacy_stub" || act === "terms_stub") {
                        this.callbacks?.onInfo?.("Právní informace jsou v tréninkovém simulátoru pouze ilustrační.");
                    }
                });
            });

            // Preview device toggle
            c.querySelectorAll("[data-fm-device]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.previewDevice = btn.getAttribute("data-fm-device");
                    this.render();
                });
            });

            // Add question (all 9 types!)
            c.querySelectorAll("[data-fm-add-q]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const type = btn.getAttribute("data-fm-add-q");
                    const newQ = createQuestionByType(type, this.nextId());
                    s.questions.push(newQ);
                    s.activeQuestionIndex = s.questions.length - 1;
                    s.moreMenuOpen = false;
                    s.view = "editor";
                    this.render();
                    this.infoBeforeAction(`Přidána nová otázka typu „${btn.textContent.trim()}“.`, { action: "forms_create_questions", completed: true });
                });
            });

            // Question card select + context menu
            c.querySelectorAll("[data-fm-q]").forEach(card => {
                card.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const idx = Number(card.getAttribute("data-fm-q"));
                    if (s.activeQuestionIndex !== idx) {
                        s.activeQuestionIndex = idx;
                        this.render();
                    }
                });
                card.addEventListener("contextmenu", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    s.ctxMenu = { x: e.clientX, y: e.clientY, kind: "question", index: Number(card.getAttribute("data-fm-q")) };
                    this.render();
                });
            });

            // Question inline edits (persisted without losing focus!)
            c.querySelectorAll("[data-fm-q-title]").forEach(inp => {
                inp.addEventListener("input", (e) => {
                    const idx = Number(inp.getAttribute("data-fm-q-title"));
                    if (s.questions[idx]) s.questions[idx].title = e.target.value;
                });
            });
            c.querySelectorAll("[data-fm-q-subtitle]").forEach(inp => {
                inp.addEventListener("input", (e) => {
                    const idx = Number(inp.getAttribute("data-fm-q-subtitle"));
                    if (s.questions[idx]) s.questions[idx].subtitle = e.target.value;
                });
            });
            c.querySelectorAll("[data-fm-q-pts]").forEach(inp => {
                inp.addEventListener("input", (e) => {
                    const idx = Number(inp.getAttribute("data-fm-q-pts"));
                    if (s.questions[idx]) s.questions[idx].points = Math.max(0, Number(e.target.value) || 0);
                });
            });
            c.querySelectorAll("[data-fm-opt-edit]").forEach(inp => {
                inp.addEventListener("input", (e) => {
                    const [qi, oi] = inp.getAttribute("data-fm-opt-edit").split(":").map(Number);
                    if (s.questions[qi]?.options) s.questions[qi].options[oi] = e.target.value;
                });
            });
            c.querySelectorAll("[data-fm-opt-add]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const qi = Number(btn.getAttribute("data-fm-opt-add"));
                    const q = s.questions[qi];
                    if (q?.options) {
                        q.options.push(`Možnost ${q.options.length + 1}`);
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-fm-opt-del]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const [qi, oi] = btn.getAttribute("data-fm-opt-del").split(":").map(Number);
                    const q = s.questions[qi];
                    if (q?.options && q.options.length > 1) {
                        q.options.splice(oi, 1);
                        if (q.correctOptions) {
                            q.correctOptions = q.correctOptions.filter(x => x !== oi).map(x => x > oi ? x - 1 : x);
                        }
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-fm-opt-correct]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const [qi, oi] = btn.getAttribute("data-fm-opt-correct").split(":").map(Number);
                    const q = s.questions[qi];
                    if (!q) return;
                    q.correctOptions = q.correctOptions || [];
                    if (q.multiSelect) {
                        const pos = q.correctOptions.indexOf(oi);
                        if (pos >= 0) q.correctOptions.splice(pos, 1);
                        else q.correctOptions.push(oi);
                    } else {
                        q.correctOptions = [oi];
                    }
                    this.render();
                });
            });
            c.querySelectorAll("[data-fm-rating-levels]").forEach(sel => {
                sel.addEventListener("change", (e) => {
                    e.stopPropagation();
                    const qi = Number(sel.getAttribute("data-fm-rating-levels"));
                    if (s.questions[qi]) {
                        s.questions[qi].levels = Number(e.target.value) || 5;
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-fm-q-toggle]").forEach(chk => {
                chk.addEventListener("change", (e) => {
                    e.stopPropagation();
                    const field = chk.getAttribute("data-fm-q-toggle");
                    const qi = Number(chk.getAttribute("data-idx"));
                    if (s.questions[qi]) {
                        s.questions[qi][field] = chk.checked;
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-fm-q-act]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = btn.getAttribute("data-fm-q-act");
                    const idx = Number(btn.getAttribute("data-idx"));
                    this.runQuestionAction(act, idx);
                });
            });

            // Context menu actions
            c.querySelectorAll("[data-fm-ctx]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = btn.getAttribute("data-fm-ctx");
                    const idx = s.ctxMenu?.index ?? -1;
                    s.ctxMenu = null;
                    this.runQuestionAction(act, idx);
                });
            });
            c.querySelectorAll("[data-fm-home-ctx-act]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = btn.getAttribute("data-fm-home-ctx-act");
                    const id = s.ctxMenu?.id;
                    s.ctxMenu = null;
                    const idx = s.homeForms.findIndex(f => f.id === id);
                    if (idx < 0) return this.render();
                    const item = s.homeForms[idx];
                    if (act === "open") {
                        this.openFormInEditor(item);
                    } else if (act === "fav") {
                        item.favorite = !item.favorite;
                        this.render();
                    } else if (act === "dup") {
                        s.homeForms.splice(idx + 1, 0, { ...item, id: `hf_${Date.now()}`, title: `${item.title} (kopie)`, responses: 0, modified: "Právě teď", owner: CURRENT_USER });
                        this.render();
                    } else if (act === "del") {
                        s.homeForms.splice(idx, 1);
                        this.render();
                    }
                });
            });

            // Style theme switcher
            c.querySelectorAll("[data-fm-theme]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.theme = btn.getAttribute("data-fm-theme");
                    this.render();
                });
            });

            // Settings drawer controls (persisted 1:1!)
            c.querySelectorAll("[data-fm-setting]").forEach(el => {
                el.addEventListener("change", (e) => {
                    e.stopPropagation();
                    const key = el.getAttribute("data-fm-setting");
                    const st = s.settings;
                    if (key === "audience") {
                        st.audience = el.value;
                        if (st.audience === "anyone") {
                            st.recordName = false;
                            st.oneResponsePerPerson = false;
                        } else {
                            st.recordName = true;
                        }
                    } else {
                        st[key] = el.checked;
                        if (key === "saveResponses" && !el.checked) {
                            st.editResponses = false;
                        }
                    }
                    this.render();
                    if (key === "emailNotification" && el.checked) {
                        this.infoBeforeAction("E-mailové oznámení o nových odpovědích bylo zapnuto.", { action: "forms_automation", completed: true });
                        this.callbacks?.onAction?.({ action: "forms_admin_settings", completed: true });
                    } else {
                        this.infoBeforeAction("Změna v nastavení formuláře byla uložena.", { action: "forms_admin_settings", completed: true });
                    }
                });
            });
            c.querySelectorAll("[data-fm-setting-text]").forEach(el => {
                el.addEventListener("input", (e) => {
                    const key = el.getAttribute("data-fm-setting-text");
                    s.settings[key] = e.target.value;
                });
                el.addEventListener("change", (e) => {
                    const key = el.getAttribute("data-fm-setting-text");
                    s.settings[key] = e.target.value;
                    this.infoBeforeAction("Změna v nastavení formuláře byla uložena.", { action: "forms_admin_settings", completed: true });
                });
            });

            // Share modal audience radios synced with settings
            c.querySelectorAll("[data-fm-share-aud]").forEach(r => {
                r.addEventListener("change", (e) => {
                    e.stopPropagation();
                    s.settings.audience = r.value;
                    if (r.value === "anyone") {
                        s.settings.recordName = false;
                        s.settings.oneResponsePerPerson = false;
                    } else {
                        s.settings.recordName = true;
                    }
                    this.render();
                    this.callbacks?.onAction?.({ action: "forms_admin_settings", completed: true });
                });
            });

            // Share modal tab switch (does NOT close modal!)
            c.querySelectorAll("[data-fm-share-tab]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.shareTab = btn.getAttribute("data-fm-share-tab");
                    this.render();
                });
            });

            // Shorten URL checkbox
            c.querySelector("#fm-chk-shorten")?.addEventListener("change", (e) => {
                e.stopPropagation();
                s.shareShortened = e.target.checked;
                this.render();
                this.infoBeforeAction(
                    s.shareShortened ? "Adresa URL byla zkrácena." : "Obnovena plná adresa URL.",
                    { action: "forms_automation", completed: true }
                );
            });

            // Invite fields & channels
            c.querySelector("#fm-invite-to")?.addEventListener("input", (e) => { s.shareInviteTo = e.target.value; });
            c.querySelector("#fm-invite-msg")?.addEventListener("input", (e) => { s.shareInviteMsg = e.target.value; });
            c.querySelector("#fm-chk-outlook")?.addEventListener("change", (e) => {
                s.shareOutlook = e.target.checked;
                this.render();
            });
            c.querySelector("#fm-chk-teams")?.addEventListener("change", (e) => {
                s.shareTeams = e.target.checked;
                this.render();
            });
            c.querySelector("#fm-embed-w")?.addEventListener("input", (e) => {
                s.embedWidth = e.target.value;
                this.updateEmbedSnippetLive();
            });
            c.querySelector("#fm-embed-h")?.addEventListener("input", (e) => {
                s.embedHeight = e.target.value;
                this.updateEmbedSnippetLive();
            });

            // Share modal action buttons
            c.querySelectorAll("[data-fm-share-action]").forEach(btn => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const act = btn.getAttribute("data-fm-share-action");
                    if (act === "copy_link") {
                        this.copyTextQuietly(this.getShareUrl());
                        s.shareCopied = true;
                        this.render();
                        if (this._copyTimer) clearTimeout(this._copyTimer);
                        this._copyTimer = setTimeout(() => {
                            if (this.state) {
                                this.state.shareCopied = false;
                                if (this.state.shareModalOpen) this.render();
                            }
                        }, 2000);
                        this.infoBeforeAction("Odkaz byl zkopírován do schránky.", { action: "forms_automation", completed: true });
                    } else if (act === "send_invite") {
                        if (!s.shareOutlook && !s.shareTeams) {
                            this.callbacks?.onMistake?.("Vyberte alespoň jeden kanál (Outlook nebo Teams).");
                            return;
                        }
                        s.shareModalOpen = false;
                        this.render();
                        this.infoBeforeAction("Pozvánka k vyplnění formuláře byla odeslána.", { action: "forms_automation", completed: true });
                    } else if (act === "download_qr") {
                        this.downloadQrSvg();
                        this.infoBeforeAction("QR kód formuláře byl stažen jako obrázek SVG.", { action: "forms_automation", completed: true });
                    } else if (act === "copy_embed") {
                        const ta = c.querySelector("#fm-embed-textarea");
                        if (ta) this.copyTextQuietly(ta.value);
                        this.infoBeforeAction("Kód pro vložení formuláře (iframe) byl zkopírován.", { action: "forms_automation", completed: true });
                    }
                });
            });

            // Respondent answer inputs (all persisted in s.answers[q.id]!)
            c.querySelectorAll("[data-fm-ans-qid]").forEach(inp => {
                inp.addEventListener("change", () => {
                    const qid = Number(inp.getAttribute("data-fm-ans-qid"));
                    const isMulti = inp.getAttribute("data-fm-ans-multi") === "1";
                    if (isMulti) {
                        const cur = Array.isArray(s.answers[qid]) ? [...s.answers[qid]] : [];
                        const val = inp.value;
                        if (inp.checked && !cur.includes(val)) cur.push(val);
                        if (!inp.checked) {
                            const p = cur.indexOf(val);
                            if (p >= 0) cur.splice(p, 1);
                        }
                        s.answers[qid] = cur;
                    } else {
                        s.answers[qid] = inp.value;
                    }
                    delete s.validationErrors[qid];
                    if (s.settings.showProgressBar) this.render();
                });
            });
            c.querySelectorAll("[data-fm-ans-text]").forEach(inp => {
                inp.addEventListener("input", () => {
                    const qid = Number(inp.getAttribute("data-fm-ans-text"));
                    s.answers[qid] = inp.value;
                    delete s.validationErrors[qid];
                });
            });
            c.querySelectorAll("[data-fm-ans-rating]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const [qid, val] = btn.getAttribute("data-fm-ans-rating").split(":").map(Number);
                    s.answers[qid] = val;
                    delete s.validationErrors[qid];
                    this.render();
                });
            });
            c.querySelectorAll("[data-fm-ans-nps]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const [qid, val] = btn.getAttribute("data-fm-ans-nps").split(":").map(Number);
                    s.answers[qid] = val;
                    delete s.validationErrors[qid];
                    this.render();
                });
            });
            c.querySelectorAll("[data-fm-rank-move]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const [qidStr, idxStr, dir] = btn.getAttribute("data-fm-rank-move").split(":");
                    const qid = Number(qidStr);
                    const idx = Number(idxStr);
                    const q = s.questions.find(x => x.id === qid);
                    if (!q) return;
                    const arr = Array.isArray(s.answers[qid]) ? [...s.answers[qid]] : [...(q.options || [])];
                    const target = dir === "up" ? idx - 1 : idx + 1;
                    if (target >= 0 && target < arr.length) {
                        const tmp = arr[idx];
                        arr[idx] = arr[target];
                        arr[target] = tmp;
                        s.answers[qid] = arr;
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-fm-ans-likert]").forEach(inp => {
                inp.addEventListener("change", () => {
                    const [qid, ri, ci] = inp.getAttribute("data-fm-ans-likert").split(":").map(Number);
                    s.answers[qid] = { ...(s.answers[qid] || {}), [ri]: ci };
                    delete s.validationErrors[qid];
                });
            });
            c.querySelectorAll("[data-fm-ans-upload]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const qid = Number(btn.getAttribute("data-fm-ans-upload"));
                    s.answers[qid] = "priloha_ukazka.pdf";
                    delete s.validationErrors[qid];
                    this.render();
                });
            });

            // Respondent submit
            c.querySelector("#fm-btn-submit-quiz")?.addEventListener("click", () => {
                if (s.previewFrom) {
                    this.callbacks?.onInfo?.("Náhled – odpověď se ve skutečnosti neodesílá.");
                    return;
                }
                const errs = {};
                s.questions.forEach(q => {
                    if (q.type !== "section" && q.required && !this.isQuestionAnswered(q)) {
                        errs[q.id] = true;
                    }
                });
                if (Object.keys(errs).length > 0) {
                    s.validationErrors = errs;
                    this.render();
                    this.callbacks?.onMistake?.("Neodpověděl(a) jsi na všechny povinné otázky. Vyber odpověď u označených otázek a zkus to znovu.");
                    return;
                }
                s.submitted = true;
                s.validationErrors = {};
                this.render();
                this.callbacks?.onAction?.({ action: "forms_fill_quiz", completed: true });
            });
        },

        runQuestionAction(act, idx) {
            const s = this.state;
            if (idx < 0 || !s.questions[idx]) return this.render();
            if (act === "edit") {
                s.activeQuestionIndex = idx;
            } else if (act === "dup") {
                const src = s.questions[idx];
                const clone = {
                    ...src,
                    id: this.nextId(),
                    options: src.options ? [...src.options] : undefined,
                    correctOptions: src.correctOptions ? [...src.correctOptions] : undefined,
                    rows: src.rows ? [...src.rows] : undefined,
                    columns: src.columns ? [...src.columns] : undefined
                };
                s.questions.splice(idx + 1, 0, clone);
                s.activeQuestionIndex = idx + 1;
            } else if (act === "up" && idx > 0) {
                const tmp = s.questions[idx];
                s.questions[idx] = s.questions[idx - 1];
                s.questions[idx - 1] = tmp;
                s.activeQuestionIndex = idx - 1;
            } else if (act === "down" && idx < s.questions.length - 1) {
                const tmp = s.questions[idx];
                s.questions[idx] = s.questions[idx + 1];
                s.questions[idx + 1] = tmp;
                s.activeQuestionIndex = idx + 1;
            } else if (act === "req") {
                s.questions[idx].required = !s.questions[idx].required;
            } else if (act === "branch") {
                this.callbacks?.onInfo?.("Větvení otázek umožňuje přesměrovat respondenta podle zvolené odpovědi.");
            } else if (act === "del") {
                s.questions.splice(idx, 1);
                s.activeQuestionIndex = -1;
            }
            this.render();
        },

        updateEmbedSnippetLive() {
            const ta = this.container?.querySelector("#fm-embed-textarea");
            if (!ta) return;
            const shareUrl = this.getShareUrl();
            ta.value = `<iframe width="${this.state.embedWidth}" height="${this.state.embedHeight}" src="${shareUrl}&embed=true" frameborder="0" marginwidth="0" marginheight="0" style="border: none; max-width:100%; max-height:100vh" allowfullscreen webkitallowfullscreen mozallowfullscreen msallowfullscreen> </iframe>`;
        },

        copyTextQuietly(text) {
            try {
                if (navigator.clipboard?.writeText) {
                    navigator.clipboard.writeText(text).catch(() => {});
                }
            } catch (_) {}
        },

        downloadQrSvg() {
            try {
                const svg = generateQrSvg(this.getShareUrl(), 256);
                const blob = new Blob([svg], { type: "image/svg+xml;charset=utf-8" });
                const url = URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = url;
                a.download = "forms-qr-kod.svg";
                document.body.appendChild(a);
                a.click();
                a.remove();
                setTimeout(() => URL.revokeObjectURL(url), 1000);
            } catch (_) {}
        }
    };
})();
